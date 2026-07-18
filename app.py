import streamlit as st
import re, random
from io import BytesIO
from copy import deepcopy
from collections import defaultdict
from docx import Document
from docx.shared import Inches, Pt
from docx.oxml.ns import qn
import zipfile

# -----------------------
# Regex Patterns
# -----------------------
NUM_PREFIX_RE = re.compile(r'^\s*(\d+)\s*[\.\)]?') 
CO_STRICT_RE = re.compile(r'(CO[1-6])[:\-\s]+(.*?)(?=CO[1-6]|$)', re.I | re.DOTALL)

# -----------------------
# Helper Functions
# -----------------------
def extract_images_from_cell(cell):
    images = []
    for blip in cell._element.xpath(".//*[local-name()='blip']"):
        rId = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
        if rId:
            try:
                part = cell.part.related_parts[rId]
                images.append(BytesIO(part.blob))
            except Exception: pass
    return images

def extract_month_only(full_header):
    match = re.search(r'^(.*?)(?=\s+REGULAR|\s+ARREAR|\s+EXAMINATIONS)', full_header, re.I)
    return match.group(1).strip() if match else "APR/MAY"

def copy_cell_content_preserving_everything(target_cell, source_cell):
    """
    Copy all content from source cell to target cell, preserving:
    - Text formatting
    - Tables
    - Images (by extracting and re-embedding)
    - Equations (OMML) - copied directly as they don't need relationship updates
    - All other elements
    """
    source_tc = source_cell._tc
    target_tc = target_cell._tc
    
    # First, extract images from source cell (we'll re-add them properly)
    images = []
    for blip in source_cell._element.xpath(".//*[local-name()='blip']"):
        rId = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
        if rId:
            try:
                part = source_cell.part.related_parts[rId]
                images.append(BytesIO(part.blob))
            except Exception:
                pass
    
    # Copy all children except cell properties
    for child in source_tc:
        if child.tag != qn('w:tcPr'):
            # Check if this element contains a drawing (image)
            has_drawing = len(child.xpath(".//*[local-name()='drawing']")) > 0
            
            if not has_drawing:
                # Copy everything else directly (text, OMML equations, tables, etc.)
                target_tc.append(deepcopy(child))
            else:
                # For paragraphs with images, copy text but skip images (we'll add them back)
                new_p = deepcopy(child)
                # Remove all drawings from the copied paragraph
                for drawing in new_p.xpath(".//*[local-name()='drawing']"):
                    parent = drawing.getparent()
                    if parent is not None:
                        parent.remove(drawing)
                # Only append if the paragraph has content after removing images
                if new_p.xpath(".//*[local-name()='t']"):  # Has text content
                    target_tc.append(new_p)
    
    # Now re-add images properly to the target cell
    for img_stream in images:
        img_stream.seek(0)
        try:
            target_cell.add_paragraph().add_run().add_picture(img_stream, width=Inches(2.5))
        except Exception:
            pass  # Silently skip if image can't be added
    
    return images  # Return images in case we need them

# -----------------------
# Logic: Data Extraction
# -----------------------
def extract_bank_data(uploaded_file):
    doc = Document(BytesIO(uploaded_file.read()))
    questions = []
    co_map = {} 
    header_info = {
        "reg": "2021", 
        "branch": "Common", 
        "semester": "", 
        "course_code": "COURSE", 
        "course_title": "", 
        "exam_month": "APR/MAY", 
        "degree": "B.E",
        "full_course_info": "",
        "common": ""
    }
    
    def find_cos_in_text(text):
        matches = CO_STRICT_RE.finditer(text)
        for m in matches:
            co_id = m.group(1).upper().strip()
            co_desc = re.sub(r'\s+', ' ', m.group(2)).strip()
            co_map[co_id] = co_desc

    # Scan Paragraphs for Header Info
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    for i, text in enumerate(paras):
        u_text = text.upper()
        find_cos_in_text(text)
        
        if "REGULATION" in u_text or "REG " in u_text:
            m = re.search(r'(\d{4,})', text)
            if m: header_info["reg"] = m.group(1)
        
        elif "EXAMINATIONS" in u_text: 
            header_info["exam_month"] = extract_month_only(u_text)
            
        elif any(x in u_text for x in ["B.E", "B.TECH"]):
            header_info["degree"] = text
            if i + 1 < len(paras) and "SEMESTER" not in paras[i+1].upper():
                header_info["branch"] = paras[i+1]
        
        elif "SEMESTER" in u_text:
            header_info["semester"] = text.replace("Semester", "").replace("semester", "").strip()
            if header_info["branch"] == "Common" and i > 0:
                prev = paras[i-1].upper()
                if not any(x in prev for x in ["B.E", "B.TECH", "EXAMINATIONS"]):
                    header_info["branch"] = paras[i-1]

    # Scan Tables for Course Info and Questions
    #
    # FIX: unit/bloom/question column indices now persist ACROSS tables
    # instead of being reset to None for every new table. Some question
    # banks have unit tables (e.g. the "4B" table) that are missing their
    # own header row ("Q.No | Questions | CO's | Unit | Bloom's Level").
    # With the old per-table reset, any table lacking a header row was
    # silently skipped in full (its unit_col_idx never got set), which is
    # why questions for that unit tag would vanish even though they exist
    # in the document. Keeping the last known-good column layout and only
    # updating it when a genuine header row is found fixes this.
    unit_col_idx = None
    bloom_col_idx = None
    question_col_idx = None

    for table in doc.tables:
        for i, row in enumerate(table.rows):
            cells_text = [c.text.strip() for c in row.cells]
            for txt in cells_text: find_cos_in_text(txt)

            if len(cells_text) < 2: continue
            row_blob = " ".join(cells_text).upper()
            
            if "COURSE CODE" in row_blob and i + 1 < len(table.rows):
                header_info["course_code"] = table.rows[i+1].cells[0].text.strip()
                header_info["course_title"] = table.rows[i+1].cells[1].text.strip()
                header_info["full_course_info"] = f"{header_info['course_code']} – {header_info['course_title']}"
            
            # Detect header row and (re)find column indices dynamically.
            # No longer gated on `unit_col_idx is None` -- if a table DOES
            # have its own header row we still want to re-sync the indices
            # to it (banks aren't always perfectly consistent column-wise),
            # but if it doesn't, the indices from the last table carry over.
            if any('unit' in c.lower() for c in cells_text):
                for idx, cell_text in enumerate(cells_text):
                    if 'unit' in cell_text.lower():
                        unit_col_idx = idx
                    if 'bloom' in cell_text.lower():
                        bloom_col_idx = idx
                    if 'question' in cell_text.lower():
                        question_col_idx = idx
                continue  # Skip the header row itself
            
            # Extract questions using the known UNIT column
            if unit_col_idx is not None and len(cells_text) > unit_col_idx:
                # Check if this is a question row (not answer row, not header)
                q_no = cells_text[0].strip()
                is_ans_row = "ANS" in cells_text[0].upper()
                # Header detection: only first row with 'Q.NO' in first column
                is_header = q_no.upper() in ['Q.NO', 'Q. NO', 'SNO', 'S.NO']
                
                # Question rows either have a number with "." or are non-answer rows
                if not is_ans_row and not is_header and len(cells_text) > unit_col_idx:
                    unit_tag_raw = cells_text[unit_col_idx].strip()
                    bloom = cells_text[bloom_col_idx].strip() if bloom_col_idx and len(cells_text) > bloom_col_idx else "K1"

                    # Normalize the unit tag so variations like "4b", "4 B",
                    # "4-B" all resolve to the same canonical "4B" form.
                    m_tag = re.match(r'^\s*([1-5])\s*[-]?\s*([ABC])', unit_tag_raw, re.I)
                    unit_tag = f"{m_tag.group(1)}{m_tag.group(2).upper()}" if m_tag else None

                    # Only process if we have a valid unit tag
                    if unit_tag:
                        # Look for answer in next row
                        ans_cell = None
                        if i + 1 < len(table.rows):
                            next_row = table.rows[i+1]
                            if len(next_row.cells) > 0 and "ANS" in next_row.cells[0].text.upper():
                                ans_cell = next_row.cells[1]
                        
                        questions.append({
                            "id": random.random(),
                            "tag": unit_tag,
                            "bloom": bloom,
                            "q_cell": row.cells[question_col_idx] if question_col_idx else row.cells[1],
                            "ans_cell": ans_cell
                        })
    
    return questions, header_info, co_map

def get_tag_for_slot(slot_num, exam_type, unit_part_c):
    """Map slot numbers to unit tags based on exam type"""
    if exam_type == "CAT 1":
        if 1 <= slot_num <= 2: return "1A"
        if 3 <= slot_num <= 4: return "2A"
        if slot_num == 5:      return random.choice(["1A", "2A"])
        if 6 <= slot_num <= 7: return "1B"
        if 8 <= slot_num <= 9: return "2B"
        if 10 <= slot_num <= 11: return f"{unit_part_c}C"
    elif exam_type == "CAT 2":
        if 1 <= slot_num <= 2: return "3A"
        if 3 <= slot_num <= 4: return "4A"
        if slot_num == 5:      return random.choice(["3A", "4A"])
        if 6 <= slot_num <= 7: return "3B"
        if 8 <= slot_num <= 9: return "4B"
        if 10 <= slot_num <= 11: return f"{unit_part_c}C"
    elif exam_type == "EndSem":
        if 1 <= slot_num <= 10: return f"{(slot_num-1)//2 + 1}A"
        if 11 <= slot_num <= 20: return f"{(slot_num-11)//2 + 1}B"
        if 21 <= slot_num <= 22: return f"{unit_part_c}C"
    return None

# -----------------------
# Logic: Document Assembly
# -----------------------
def assemble_doc(template_bytes, selected_map, header_info, co_map, mode, qp_code):
    doc = Document(BytesIO(template_bytes))
    
    def process_container(container):
        for p in container.paragraphs:
            orig, mod = p.text, False
            u_orig = orig.upper()
            
            if "QUESTION PAPER CODE" in u_orig:
                orig = f"Question Paper Code : {qp_code}"; mod = True
            else:
                # FIX: this used to be an elif chain, so a single paragraph
                # that contains MORE THAN ONE placeholder (e.g. the template's
                # "____Degree  Branch  Name" line has both a Degree and a
                # Branch Name placeholder in one paragraph) would only get
                # its FIRST matching placeholder replaced -- "____Degree" got
                # swapped for "B.Tech" but "Branch  Name" was left literally
                # in the output. Using independent `if`s lets every matching
                # placeholder in a paragraph get replaced.
                if "EXAMINATIONS" in u_orig:
                    cat = "ARREAR" if "ARREAR" in u_orig else "REGULAR"
                    orig = f"{header_info['exam_month']} {cat} EXAMINATIONS"; mod = True
                if "DEGREE" in u_orig:
                    orig = re.sub(r'_+\s*Degree', header_info["degree"], orig, flags=re.I); mod = True
                if "BRANCH NAME" in u_orig:
                    # `_*` (zero-or-more) instead of `_+` (one-or-more):
                    # after the Degree replacement above runs on the same
                    # paragraph, any leading underscores are already gone,
                    # so this must still match "Branch  Name" on its own.
                    orig = re.sub(r'_*\s*Branch\s*Name', header_info["branch"], orig, flags=re.I); mod = True
                if "SEMESTER" in u_orig:
                    orig = re.sub(r'_+\s*Semester', f"{header_info['semester']} Semester", orig, flags=re.I); mod = True
                if "REGULATION" in u_orig:
                    # FIX: template has a literal "R2023" placeholder here,
                    # not underscores, so the old `_{2,}`-only pattern never
                    # matched and the regulation year never got updated to
                    # the bank's actual value. Now matches either style.
                    orig = re.sub(r'R\d{4}|_{2,}', f"R{header_info['reg']}", orig); mod = True
                if "COURSE CODE – COURSE TITLE" in u_orig:
                    orig = orig.replace("Course Code – Course Title", header_info["full_course_info"]); mod = True
                if "COMMON TO" in u_orig:
                    orig = re.sub(r'\(Common to [_\s]*\)', f"(Common to {header_info['common']})", orig, flags=re.I); mod = True

            if mod:
                p.text = ""; run = p.add_run(re.sub(r'\s{2,}', ' ', orig))
                if "CO" not in orig: 
                    run.bold = True
                    p.alignment = 1

    process_container(doc)

    # Replace CO Table
    for table in doc.tables:
        for row in table.rows:
            raw_t = row.cells[0].text.strip().upper()
            co_match = re.match(r'^CO([1-6])', raw_t)
            if co_match:
                co_id = f"CO{co_match.group(1)}"
                desc = co_map.get(co_id, f"{co_id} description not found")
                main_cell = row.cells[0]
                for other in row.cells[1:]: main_cell = main_cell.merge(other)
                main_cell.text = f"{co_id}: {desc}"
                for p in main_cell.paragraphs:
                    for r in p.runs: r.font.size = Pt(10)
            else:
                for cell in row.cells: process_container(cell)

    # Fill Questions
    for (ti, ri), q in selected_map.items():
        if ti >= len(doc.tables) or ri >= len(doc.tables[ti].rows): continue
        cells = doc.tables[ti].rows[ri].cells
        
        if q == "TAG_NOT_FOUND":
            cells[1].text = "QUESTION NOT FOUND"
            continue
        
        # Clear the question cell first
        cells[1].text = ""
        
        # Copy question content (this already includes images, tables, equations, etc.)
        copy_cell_content_preserving_everything(cells[1], q["q_cell"])
        
        # For faculty mode, append the answer
        if mode == "Faculty" and q["ans_cell"]:
            # Add separator
            sep_para = cells[1].add_paragraph()
            sep_run = sep_para.add_run("\n========== ANSWER ==========")
            sep_run.bold = True
            
            # Copy answer content preserving all formatting
            copy_cell_content_preserving_everything(cells[1], q["ans_cell"])
        
        # Fill CO and Bloom columns
        cells[2].text = f"CO{q['tag'][0]}"
        if len(cells) > 3: 
            cells[3].text = q["bloom"]

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()

# -----------------------
# Streamlit UI
# -----------------------
st.set_page_config("Smart QP Generator", layout="wide")
st.title("📑 Smart QP Generator")

if 's_zip_data' not in st.session_state: st.session_state.s_zip_data = None
if 'f_zip_data' not in st.session_state: st.session_state.f_zip_data = None

with st.sidebar:
    st.header("Upload Files")
    t_file = st.file_uploader("1. Template (.docx)", type="docx")
    b_file = st.file_uploader("2. Question Bank (.docx)", type="docx")
    st.divider()
    exam_mode = st.radio("3. Exam Mode", ["CAT 1", "CAT 2", "EndSem"])
    
    col_a, col_b = st.columns(2)
    with col_a:
        c1 = st.text_input("Set 1: Common to", "All")
        qp1 = st.text_input("Set 1: QP Code", "1001")
    with col_b:
        c2 = st.text_input("Set 2: Common to", "All")
        qp2 = st.text_input("Set 2: QP Code", "1002")

    u_opts = [1,2] if exam_mode=="CAT 1" else [3,4] if exam_mode=="CAT 2" else [1,2,3,4,5]
    pc1 = st.selectbox("Set 1 Part C Unit", u_opts)
    pc2 = st.selectbox("Set 2 Part C Unit", u_opts, index=len(u_opts)-1)

if st.button("🚀 Generate Papers"):
    if t_file and b_file:
        qs, h_info, co_map = extract_bank_data(b_file)
        course_slug = re.sub(r'[^\w\-]', '_', h_info["course_code"])
        
        with st.expander("Extracted Metadata & Questions"):
            st.write(f"**Degree:** {h_info['degree']} | **Branch:** {h_info['branch']}")
            st.write(f"**Total Questions Extracted:** {len(qs)}")
            
            # Show unit distribution
            by_tag = defaultdict(list)
            for q in qs: by_tag[q["tag"]].append(q)
            st.write("**Questions by Unit:**")
            for tag in sorted(by_tag.keys()):
                st.write(f"  - {tag}: {len(by_tag[tag])} questions")
            
            st.divider()
            st.write("**Course Outcomes:**")
            st.table([{"CO": k, "Description": v} for k, v in sorted(co_map.items())])
            
        t_bytes = t_file.getvalue()
        doc_t = Document(BytesIO(t_bytes))
        
        # Identify slots in template
        all_slots = []
        for ti, table in enumerate(doc_t.tables):
            for ri, row in enumerate(table.rows):
                if row.cells:
                    m = NUM_PREFIX_RE.match(row.cells[0].text.strip())
                    if m: all_slots.append({"ti": ti, "ri": ri, "sn": int(m.group(1))})

        st.write(f"**Template Slots Found:** {len(all_slots)}")

        # Slots are grouped into consecutive-slot pairs when they share the same
        # unit tag (e.g. Q16(a) / Q16(b) "OR" pairs). This is derived directly
        # from get_tag_for_slot, so CAT1/CAT2/EndSem all work automatically.
        sorted_slots = sorted(all_slots, key=lambda s: s["sn"])

        # Tracks question ids used in EITHER set so far, so Set 2 never repeats
        # a question already placed in Set 1 (and vice versa).
        global_used_ids = set()

        sz_buf, fz_buf = BytesIO(), BytesIO()
        with zipfile.ZipFile(sz_buf, "w") as sz, zipfile.ZipFile(fz_buf, "w") as fz:
            for i in range(2):
                set_num = i + 1
                cur_pc, cur_qp = (pc1, qp1) if i==0 else (pc2, qp2)
                
                h = h_info.copy()
                h["common"] = c1 if i==0 else c2
                
                sel = {}
                by_tag = defaultdict(list)
                for q in qs: by_tag[q["tag"]].append(q)

                # Pre-compute each slot's tag once (some tags, like the CAT1/CAT2
                # slot-5 "either unit" slot, are randomised per call).
                slot_tags = [(s, get_tag_for_slot(s["sn"], exam_mode, cur_pc)) for s in sorted_slots]

                # Flag upfront if any needed tag has zero matching questions in
                # the bank, so it's obvious *why* a slot will say "QUESTION NOT FOUND".
                missing = defaultdict(list)
                for s, tag in slot_tags:
                    if tag and not by_tag.get(tag):
                        missing[tag].append(s["sn"])
                if missing:
                    lines = "; ".join(f"**{tag}** (slot {', '.join(map(str, sns))})" for tag, sns in sorted(missing.items()))
                    st.warning(f"⚠️ Set {set_num}: no questions found in the bank for: {lines}. "
                               f"Check the 'Questions by Unit' list above — the bank's unit tag for these probably doesn't match what's expected.")

                # Debug: Show mapping
                st.write(f"\n**Set {set_num} Mapping:**")

                def pick_one(tag, exclude_ids):
                    """Pick a question for `tag`, preferring ones not yet used
                    anywhere (this set or the other set); fall back to allowing
                    a repeat only if the tag truly has no unused questions left."""
                    pool = [q for q in by_tag.get(tag, []) if q["id"] not in exclude_ids]
                    if not pool:
                        pool = by_tag.get(tag, [])
                    return random.choice(pool) if pool else "TAG_NOT_FOUND"

                idx = 0
                while idx < len(slot_tags):
                    s, tag = slot_tags[idx]
                    is_pair = (
                        tag is not None
                        and idx + 1 < len(slot_tags)
                        and slot_tags[idx + 1][1] == tag
                    )

                    if is_pair:
                        # ---- OR pair: same unit AND same Bloom level ----
                        s2, _ = slot_tags[idx + 1]

                        chosen1 = pick_one(tag, global_used_ids)
                        if isinstance(chosen1, dict):
                            global_used_ids.add(chosen1["id"])
                            bloom1 = chosen1["bloom"]

                            # Prefer: unused + same Bloom level as chosen1
                            pool2 = [q for q in by_tag.get(tag, [])
                                     if q["id"] != chosen1["id"]
                                     and q["id"] not in global_used_ids
                                     and q["bloom"] == bloom1]
                            # Fallback: unused, any Bloom level (same tag/CO)
                            if not pool2:
                                pool2 = [q for q in by_tag.get(tag, [])
                                         if q["id"] != chosen1["id"]
                                         and q["id"] not in global_used_ids]
                            # Last resort: allow a repeat, same tag
                            if not pool2:
                                pool2 = [q for q in by_tag.get(tag, [])
                                         if q["id"] != chosen1["id"]]

                            chosen2 = random.choice(pool2) if pool2 else "TAG_NOT_FOUND"
                            if isinstance(chosen2, dict):
                                global_used_ids.add(chosen2["id"])
                        else:
                            chosen2 = "TAG_NOT_FOUND"

                        sel[(s["ti"], s["ri"])] = chosen1
                        sel[(s2["ti"], s2["ri"])] = chosen2

                        status1 = "✓" if isinstance(chosen1, dict) else "✗"
                        status2 = "✓" if isinstance(chosen2, dict) else "✗"
                        b1 = chosen1["bloom"] if isinstance(chosen1, dict) else "-"
                        b2 = chosen2["bloom"] if isinstance(chosen2, dict) else "-"
                        match_note = " (Bloom matched)" if isinstance(chosen1, dict) and isinstance(chosen2, dict) and b1 == b2 else ""
                        st.write(f"  Slot {s['sn']} (OR) & {s2['sn']}: {tag} {status1}[{b1}] / {status2}[{b2}]{match_note}")

                        idx += 2
                    else:
                        chosen = pick_one(tag, global_used_ids)
                        if isinstance(chosen, dict): global_used_ids.add(chosen["id"])
                        sel[(s["ti"], s["ri"])] = chosen

                        status = "✓" if isinstance(chosen, dict) else "✗"
                        st.write(f"  Slot {s['sn']}: {tag} {status}")

                        idx += 1

                base_name = f"{course_slug}_Set{set_num}"
                sz.writestr(f"{base_name}_Student.docx", assemble_doc(t_bytes, sel, h, co_map, "Student", cur_qp))
                fz.writestr(f"{base_name}_Faculty.docx", assemble_doc(t_bytes, sel, h, co_map, "Faculty", cur_qp))

        st.session_state.s_zip_data = sz_buf.getvalue()
        st.session_state.f_zip_data = fz_buf.getvalue()
        st.session_state.course_slug = course_slug
        st.success(f"✅ Successfully generated papers for {h_info['branch']}!")

if st.session_state.s_zip_data:
    st.divider()
    col1, col2 = st.columns(2)
    col1.download_button("📥 Download Student ZIP", st.session_state.s_zip_data, f"{st.session_state.course_slug}_Student.zip", use_container_width=True)
    col2.download_button("📥 Download Faculty ZIP", st.session_state.f_zip_data, f"{st.session_state.course_slug}_Faculty.zip", use_container_width=True)