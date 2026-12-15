import io
import json
import os
import re
import urllib.parse
import streamlit as st
from pypdf import PdfReader
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls
from openpyxl import Workbook
from google import genai
from google.genai import types
from gtts import gTTS
import matplotlib.pyplot as plt

# ==========================================
# ১. পেজ কনফিগারেশন ও কাস্টম CSS
# ==========================================
st.set_page_config(
    page_title="StudyRoom Agentic AI",
    page_icon="🤖",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .main-header {
        font-size: 2.2rem;
        font-weight: 800;
        color: #111827;
        margin-bottom: 0.1rem;
    }
    .sub-header {
        font-size: 0.95rem;
        color: #6B7280;
        margin-bottom: 1.5rem;
    }
    .download-card {
        background-color: #F0FDF4;
        border: 1px solid #86EFAC;
        border-radius: 10px;
        padding: 14px 18px;
        margin-top: 10px;
        margin-bottom: 15px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==========================================
# ২. API ক্লায়েন্ট সেটআপ
# ==========================================
api_key = None
if "GEMINI_API_KEY" in st.secrets:
    api_key = st.secrets["GEMINI_API_KEY"]
elif os.getenv("GEMINI_API_KEY"):
    api_key = os.getenv("GEMINI_API_KEY")

if not api_key:
    st.error("⚠️ GEMINI_API_KEY পাওয়া যায়নি। Streamlit Secrets অথবা Environment Variable-এ API Key যুক্ত করুন।")
    st.stop()

client = genai.Client(api_key=api_key)
MODEL_ID = "gemini-2.5-flash"

# ==========================================
# ৩. সেশন স্টেট ইনিশিয়ালাইজেশন
# ==========================================
if "messages" not in st.session_state:
    st.session_state.messages = []

if "pdf_pages" not in st.session_state:
    st.session_state.pdf_pages = {}  # {page_num: text}

if "pdf_name" not in st.session_state:
    st.session_state.pdf_name = ""

# প্রতিটি মেসেজের সাথে যুক্ত ডাউনলোডযোগ্য ফাইল সংরক্ষণের জন্য
# ফরম্যাট: {msg_index: [{"filename": ..., "bytes": ..., "mime": ..., "label": ...}]}
if "message_files" not in st.session_state:
    st.session_state.message_files = {}

# বর্তমান টার্নের টুল আউটপুট অস্থায়ীভাবে ধরার বাফার
if "pending_files" not in st.session_state:
    st.session_state.pending_files = []


# ==========================================
# ৪. হেল্পার ফাংশন (ফন্ট, কলাম, চিত্র ও ফাইল তৈরি)
# ==========================================
def set_bangla_font(run, font_name="Kalpurush", size_pt=11, bold=False, italic=False):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)


def set_section_columns(section, num_cols=2, space_twips=360):
    sectPr = section._sectPr
    cols = sectPr.xpath("./w:cols")
    if cols:
        cols_el = cols[0]
    else:
        cols_el = OxmlElement("w:cols")
        sectPr.append(cols_el)
    cols_el.set(qn("w:num"), str(num_cols))
    cols_el.set(qn("w:space"), str(space_twips))
    cols_el.set(qn("w:sep"), "1")


def set_cell_shading(cell, fill_hex="F3F4F6"):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def generate_diagram_image(diagram_spec: str) -> io.BytesIO | None:
    """ভেনচিত্র, তীরচিত্র বা সহজ লেখচিত্র PNG হিসেবে তৈরি করে"""
    if not diagram_spec or not diagram_spec.strip():
        return None
    try:
        fig, ax = plt.subplots(figsize=(3.2, 2.0), dpi=180)
        spec_lower = diagram_spec.lower()

        if "venn" in spec_lower or "ভেন" in spec_lower:
            c1 = plt.Circle((0.38, 0.5), 0.28, color="#3B82F6", alpha=0.25, ec="#1D4ED8", lw=1.5)
            c2 = plt.Circle((0.62, 0.5), 0.28, color="#10B981", alpha=0.25, ec="#047857", lw=1.5)
            ax.add_patch(c1)
            ax.add_patch(c2)
            ax.text(0.28, 0.5, "A", fontsize=11, fontweight="bold", ha="center", va="center")
            ax.text(0.72, 0.5, "B", fontsize=11, fontweight="bold", ha="center", va="center")
            ax.text(0.50, 0.5, "A∩B", fontsize=9, ha="center", va="center")
            ax.text(0.86, 0.85, "U", fontsize=10, fontweight="bold")
            ax.set_xlim(0, 1)
            ax.set_ylim(0, 1)
            ax.set_aspect("equal")
            ax.axis("off")

        elif "arrow" in spec_lower or "তীর" in spec_lower or "ফাংশন" in spec_lower or "অন্বয়" in spec_lower:
            from matplotlib.patches import Ellipse
            e1 = Ellipse((0.25, 0.5), 0.26, 0.75, fill=False, ec="#1F2937", lw=1.5)
            e2 = Ellipse((0.75, 0.5), 0.26, 0.75, fill=False, ec="#1F2937", lw=1.5)
            ax.add_patch(e1)
            ax.add_patch(e2)
            ax.text(0.25, 0.92, "A", ha="center", fontweight="bold")
            ax.text(0.75, 0.92, "B", ha="center", fontweight="bold")
            ys = [0.7, 0.5, 0.3]
            for i, y in enumerate(ys, start=1):
                ax.text(0.25, y, str(i), ha="center", va="center", fontsize=10)
                ax.text(0.75, y, str(i * 2), ha="center", va="center", fontsize=10)
                ax.annotate("", xy=(0.70, y), xytext=(0.30, y),
                            arrowprops=dict(arrowstyle="->", lw=1.2, color="#2563EB"))
            ax.set_xlim(0, 1)
            ax.set_ylim(0, 1)
            ax.axis("off")

        else:
            # সাধারণ স্থানাঙ্ক লেখচিত্র
            ax.axhline(0, color="black", lw=1)
            ax.axvline(0, color="black", lw=1)
            x = [-2, -1, 0, 1, 2]
            y = [v**2 for v in x]
            ax.plot(x, y, marker="o", color="#DC2626", lw=1.5)
            ax.grid(True, linestyle="--", alpha=0.4)
            ax.set_title(diagram_spec[:35], fontsize=8)

        buf = io.BytesIO()
        plt.tight_layout(pad=0.2)
        plt.savefig(buf, format="png", bbox_inches="tight")
        plt.close(fig)
        buf.seek(0)
        return buf
    except Exception:
        plt.close("all")
        return None


def clean_math_text(text: str) -> str:
    """কাঁচা LaTeX ডলার চিহ্ন সরিয়ে পরিচ্ছন্ন পাঠযোগ্য টেক্সট তৈরি করে"""
    if not text:
        return ""
    text = text.replace("$", "")
    text = text.replace("\\cup", "∪").replace("\\cap", "∩").replace("\\subset", "⊂")
    text = text.replace("\\in", "∈").replace("\\notin", "∉").replace("\\emptyset", "∅")
    text = text.replace("\\mathbb{R}", "ℝ").replace("\\mathbb{N}", "ℕ").replace("\\mathbb{Z}", "ℤ")
    text = text.replace("\\leq", "≤").replace("\\geq", "≥").replace("\\neq", "≠")
    text = text.replace("\\times", "×").replace("\\div", "÷").replace("\\pm", "±")
    text = text.replace("\\sqrt", "√").replace("\\pi", "π").replace("\\theta", "θ")
    text = text.replace("\\alpha", "α").replace("\\beta", "β").replace("\\rightarrow", "→")
    text = re.sub(r"\\frac\{([^{}]+)\}\{([^{}]+)\}", r"(\1/\2)", text)
    return text


def build_board_exam_docx(
    school_name: str,
    subject: str,
    subject_code: str,
    duration: str,
    full_marks: str,
    chapter_title: str,
    questions: list[dict],
) -> bytes:
    """বোর্ড পরীক্ষার আদলে ২-কলামের পূর্ণাঙ্গ Word (.docx) ফাইল তৈরি করে"""
    doc = Document()

    # মার্জিন সেটআপ (কমপ্যাক্ট বোর্ড ফরম্যাট)
    for section in doc.sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)

    # ১. হেডার অংশ (১ কলামে থাকবে)
    p_school = doc.add_paragraph()
    p_school.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_school.paragraph_format.space_after = Pt(2)
    r_school = p_school.add_run(school_name)
    set_bangla_font(r_school, size_pt=15, bold=True)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(2)
    r_sub = p_sub.add_run(f"বিষয়: {subject} (বহুনির্বাচনি অভীক্ষা)")
    set_bangla_font(r_sub, size_pt=12, bold=True)

    if chapter_title:
        p_ch = doc.add_paragraph()
        p_ch.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_ch.paragraph_format.space_after = Pt(4)
        r_ch = p_ch.add_run(f"অধ্যায়: {chapter_title}")
        set_bangla_font(r_ch, size_pt=10.5, italic=True)

    # সময়, বিষয় কোড ও পূর্ণমান টেবিল
    meta_table = doc.add_table(rows=1, cols=3)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_table.autofit = True
    cells = meta_table.rows[0].cells

    meta_texts = [
        f"সময়: {duration}",
        f"বিষয় কোড: {subject_code}",
        f"পূর্ণমান: {full_marks}",
    ]
    aligns = [WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT]
    for cell, txt, al in zip(cells, meta_texts, aligns):
        p = cell.paragraphs[0]
        p.alignment = al
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(txt)
        set_bangla_font(run, size_pt=10.5, bold=True)

    p_inst = doc.add_paragraph()
    p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_inst.paragraph_format.space_before = Pt(3)
    p_inst.paragraph_format.space_after = Pt(6)
    r_inst = p_inst.add_run(
        "[বিশেষ দ্রষ্টব্য: সরবরাহকৃত বহুনির্বাচনি অভীক্ষার উত্তরপত্রে প্রশ্নের ক্রমিক নম্বরের বিপরীতে প্রদত্ত বর্ণসংবলিত বৃত্তসমূহ হতে সঠিক/সর্বোৎকৃষ্ট উত্তরের বৃত্তটি বল পয়েন্ট কলম দ্বারা সম্পূর্ণ ভরাট কর। প্রতিটি প্রশ্নের মান ১।]"
    )
    set_bangla_font(r_inst, size_pt=9.5, italic=True)

    # ২. প্রশ্ন অংশের জন্য ২-কলাম সেকশন শুরু
    new_sec = doc.add_section(0)  # Continuous section break
    set_section_columns(new_sec, num_cols=2, space_twips=320)

    bn_digits = str.maketrans("0123456789", "০১২৩৪৫৬৭৮৯")
    opt_labels = [("ক", "option_a"), ("খ", "option_b"), ("গ", "option_c"), ("ঘ", "option_d")]

    for idx, q in enumerate(questions, start=1):
        q_no_bn = str(idx).translate(bn_digits)
        stem = clean_math_text(q.get("stem", ""))
        question_text = clean_math_text(q.get("question", ""))
        statements = q.get("statements", [])  # ["i. ...", "ii. ...", "iii. ..."]
        table_data = q.get("table_data", [])  # [["x", "1", "2"], ["y", "3", "5"]]
        diagram_spec = q.get("diagram_spec", "")

        # উদ্দীপক থাকলে বক্স আকারে যুক্ত করা
        if stem:
            p_stem = doc.add_paragraph()
            p_stem.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p_stem.paragraph_format.space_before = Pt(3)
            p_stem.paragraph_format.space_after = Pt(2)
            p_stem.paragraph_format.line_spacing = 1.0
            r_st = p_stem.add_run(f"উদ্দীপক: {stem}")
            set_bangla_font(r_st, size_pt=10, italic=True)

        # উদ্দীপক ছক থাকলে টেবিল আঁকা
        if table_data and isinstance(table_data, list) and len(table_data) > 0:
            cols_count = max(len(row) for row in table_data)
            tbl = doc.add_table(rows=len(table_data), cols=cols_count)
            tbl.style = "Table Grid"
            for r_i, row in enumerate(table_data):
                for c_i, val in enumerate(row):
                    cell = tbl.cell(r_i, c_i)
                    if r_i == 0:
                        set_cell_shading(cell, "E5E7EB")
                    p_c = cell.paragraphs[0]
                    p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_c.paragraph_format.space_after = Pt(0)
                    r_c = p_c.add_run(clean_math_text(str(val)))
                    set_bangla_font(r_c, size_pt=9.5, bold=(r_i == 0))

        # চিত্র থাকলে ইনলাইন ইমেজ যোগ করা
        if diagram_spec:
            img_buf = generate_diagram_image(diagram_spec)
            if img_buf:
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_after = Pt(2)
                p_img.add_run().add_picture(img_buf, width=Inches(1.8))

        # মূল প্রশ্ন
        p_q = doc.add_paragraph()
        p_q.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_q.paragraph_format.space_before = Pt(2)
        p_q.paragraph_format.space_after = Pt(1.5)
        p_q.paragraph_format.line_spacing = 1.0
        p_q.paragraph_format.keep_with_next = True
        r_qno = p_q.add_run(f"{q_no_bn}। ")
        set_bangla_font(r_qno, size_pt=10.5, bold=True)
        r_qt = p_q.add_run(question_text)
        set_bangla_font(r_qt, size_pt=10.5)

        # বহুপদী বিবৃতি (i, ii, iii) থাকলে
        if statements and isinstance(statements, list):
            for st_item in statements:
                p_s = doc.add_paragraph()
                p_s.paragraph_format.left_indent = Inches(0.2)
                p_s.paragraph_format.space_after = Pt(1)
                p_s.paragraph_format.line_spacing = 1.0
                p_s.paragraph_format.keep_with_next = True
                r_si = p_s.add_run(clean_math_text(str(st_item)))
                set_bangla_font(r_si, size_pt=10)

        # অপশনসমূহ (২x২ গ্রিড স্টাইলে এক প্যারাগ্রাফে বা ২ লাইনে)
        opt_a = clean_math_text(str(q.get("option_a", "")))
        opt_b = clean_math_text(str(q.get("option_b", "")))
        opt_c = clean_math_text(str(q.get("option_c", "")))
        opt_d = clean_math_text(str(q.get("option_d", "")))

        p_opt1 = doc.add_paragraph()
        p_opt1.paragraph_format.left_indent = Inches(0.15)
        p_opt1.paragraph_format.space_after = Pt(1)
        p_opt1.paragraph_format.line_spacing = 1.0
        p_opt1.paragraph_format.keep_with_next = True
        r_o1 = p_opt1.add_run(f"(ক) {opt_a}      (খ) {opt_b}")
        set_bangla_font(r_o1, size_pt=10)

        p_opt2 = doc.add_paragraph()
        p_opt2.paragraph_format.left_indent = Inches(0.15)
        p_opt2.paragraph_format.space_after = Pt(4)
        p_opt2.paragraph_format.line_spacing = 1.0
        r_o2 = p_opt2.add_run(f"(গ) {opt_c}      (ঘ) {opt_d}")
        set_bangla_font(r_o2, size_pt=10)

    # ৩. নিচে OMR সারি এবং উত্তরমালা (১ কলাম সেকশনে ফিরে যাওয়া)
    end_sec = doc.add_section(0)
    set_section_columns(end_sec, num_cols=1)

    p_omr_title = doc.add_paragraph()
    p_omr_title.paragraph_format.space_before = Pt(8)
    p_omr_title.paragraph_format.space_after = Pt(3)
    r_omr_t = p_omr_title.add_run("OMR উত্তরপত্র (নমুনা সারি)")
    set_bangla_font(r_omr_t, size_pt=11, bold=True)

    total_q = len(questions)
    cols_per_row = 3
    rows_needed = (total_q + cols_per_row - 1) // cols_per_row
    omr_table = doc.add_table(rows=rows_needed, cols=cols_per_row)
    omr_table.style = "Table Grid"

    for i in range(total_q):
        r_idx = i % rows_needed
        c_idx = i // rows_needed
        q_num_bn = str(i + 1).translate(bn_digits).rjust(2, "০")
        cell = omr_table.cell(r_idx, c_idx)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(1)
        run = p.add_run(f"{q_num_bn}.  (ক)  (খ)  (গ)  (ঘ)")
        set_bangla_font(run, size_pt=9.5)

    # উত্তরমালা বক্স
    p_ans_title = doc.add_paragraph()
    p_ans_title.paragraph_format.space_before = Pt(10)
    p_ans_title.paragraph_format.space_after = Pt(3)
    r_ans_t = p_ans_title.add_run("উত্তরমালা:")
    set_bangla_font(r_ans_t, size_pt=11, bold=True)

    ans_parts = []
    for idx, q in enumerate(questions, start=1):
        q_bn = str(idx).translate(bn_digits)
        ans = str(q.get("correct_answer", "ক")).strip()
        ans_parts.append(f"{q_bn}. ({ans})")

    p_ans = doc.add_paragraph()
    p_ans.paragraph_format.line_spacing = 1.15
    r_ans = p_ans.add_run("   |   ".join(ans_parts))
    set_bangla_font(r_ans, size_pt=10, bold=True)

    out_buf = io.BytesIO()
    doc.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


def build_questions_excel(questions: list[dict], tag_name: str = "StudyRoom") -> bytes:
    """StudyRoom Question Bank ফরম্যাটে .xlsx ফাইল তৈরি করে"""
    wb = Workbook()
    ws_q = wb.active
    ws_q.title = "Questions"
    ws_q.append([
        "group_id", "question", "option_a", "option_b",
        "option_c", "option_d", "correct_answer", "description", "tags"
    ])

    ws_g = wb.create_sheet(title="Groups")
    ws_g.append(["group_id", "stem"])

    group_counter = 1
    for q in questions:
        stem = q.get("stem", "").strip()
        gid = ""
        if stem:
            gid = f"G{group_counter}"
            ws_g.append([gid, stem])
            group_counter += 1

        q_text = q.get("question", "")
        stmts = q.get("statements", [])
        if stmts:
            q_text += "\n" + "\n".join(stmts)

        ans_map = {"ক": "option_a", "খ": "option_b", "গ": "option_c", "ঘ": "option_d"}
        raw_ans = str(q.get("correct_answer", "ক")).strip()
        clean_ans = ans_map.get(raw_ans, raw_ans)

        ws_q.append([
            gid,
            q_text,
            q.get("option_a", ""),
            q.get("option_b", ""),
            q.get("option_c", ""),
            q.get("option_d", ""),
            clean_ans,
            q.get("explanation", ""),
            tag_name,
        ])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ==========================================
# ৫. Gemini Agent টুল ফাংশনসমূহ
# ==========================================
def create_board_exam_paper(
    filename: str,
    school_name: str,
    subject: str,
    subject_code: str,
    duration: str,
    full_marks: str,
    chapter_title: str,
    questions_json: str,
) -> str:
    """
    বোর্ড পরীক্ষার আদলে ২-কলামের Word (.docx) প্রশ্নপত্র তৈরি করে।
    Args:
        filename: ফাইলের নাম (যেমন Higher_Math_Ch1_Ch2_Exam.docx)
        school_name: স্কুল বা প্রতিষ্ঠানের নাম
        subject: বিষয়ের নাম
        subject_code: বিষয় কোড
        duration: পরীক্ষার সময় (যেমন ৩০ মিনিট)
        full_marks: পূর্ণমান (যেমন ৩০)
        chapter_title: অধ্যায়ের নাম বা নম্বর
        questions_json: প্রশ্নগুলোর JSON লিস্ট স্ট্রিং। প্রতিটি আইটেমে থাকবে:
            stem (ঐচ্ছিক উদ্দীপক), table_data (ঐচ্ছিক ২ডি লিস্ট), diagram_spec (ঐচ্ছিক চিত্রের বিবরণ যেমন 'venn', 'arrow', 'graph'),
            question (মূল প্রশ্ন), statements (বহুপদী হলে ['i. ...', 'ii. ...', 'iii. ...']),
            option_a, option_b, option_c, option_d, correct_answer ('ক'/'খ'/'গ'/'ঘ')
    """
    try:
        questions = json.loads(questions_json)
        if not isinstance(questions, list) or len(questions) == 0:
            return "ত্রুটি: প্রশ্নের তালিকা খালি।"

        if not filename.endswith(".docx"):
            filename = f"{filename}.docx"

        docx_bytes = build_board_exam_docx(
            school_name=school_name,
            subject=subject,
            subject_code=subject_code,
            duration=duration,
            full_marks=full_marks,
            chapter_title=chapter_title,
            questions=questions,
        )

        # UI-তে রেন্ডার করার জন্য সেশন বাফারে ফাইল বাইটস সংরক্ষণ
        st.session_state.pending_files.append({
            "filename": filename,
            "bytes": docx_bytes,
            "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "label": f"📄 {filename} ডাউনলোড করুন ({len(questions)}টি প্রশ্ন)",
        })

        return f"সফলভাবে {filename} তৈরি হয়েছে এবং ডাউনলোড বাটন যুক্ত করা হয়েছে। মোট প্রশ্ন: {len(questions)}টি।"
    except Exception as e:
        return f"ফাইল তৈরিতে ত্রুটি হয়েছে: {str(e)}"


def export_questions_excel(
    filename: str,
    tag_name: str,
    questions_json: str,
) -> str:
    """
    StudyRoom Question Bank ফরম্যাটে Excel (.xlsx) ফাইল তৈরি করে।
    Args:
        filename: ফাইলের নাম (যেমন Higher_Math_MCQ.xlsx)
        tag_name: ট্যাগের নাম
        questions_json: প্রশ্নগুলোর JSON লিস্ট স্ট্রিং
    """
    try:
        questions = json.loads(questions_json)
        if not filename.endswith(".xlsx"):
            filename = f"{filename}.xlsx"

        xlsx_bytes = build_questions_excel(questions=questions, tag_name=tag_name)
        st.session_state.pending_files.append({
            "filename": filename,
            "bytes": xlsx_bytes,
            "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "label": f"📊 {filename} (Excel) ডাউনলোড করুন",
        })
        return f"সফলভাবে {filename} Excel ফাইল তৈরি হয়েছে।"
    except Exception as e:
        return f"Excel তৈরিতে ত্রুটি: {str(e)}"


# ==========================================
# ৬. সাইডবার: PDF আপলোডার ও অধ্যায়ভিত্তিক রিডার
# ==========================================
with st.sidebar:
    st.markdown("### 📚 বই / PDF আপলোড ও রিডার")
    uploaded_pdf = st.file_uploader("পাঠ্যবই বা নোট (PDF) আপলোড করুন", type=["pdf"])

    if uploaded_pdf is not None:
        if st.session_state.pdf_name != uploaded_pdf.name:
            with st.spinner("PDF পৃষ্ঠাগুলো পড়া হচ্ছে..."):
                reader = PdfReader(uploaded_pdf)
                pages_dict = {}
                for i, page in enumerate(reader.pages, start=1):
                    txt = page.extract_text() or ""
                    pages_dict[i] = txt
                st.session_state.pdf_pages = pages_dict
                st.session_state.pdf_name = uploaded_pdf.name
            st.success(f"✅ {uploaded_pdf.name} ({len(st.session_state.pdf_pages)} পৃষ্ঠা)")

    selected_context = ""
    if st.session_state.pdf_pages:
        total_p = len(st.session_state.pdf_pages)
        st.info(f"লোডকৃত ফাইল: **{st.session_state.pdf_name}** (মোট {total_p} পৃষ্ঠা)")
        col_p1, col_p2 = st.columns(2)
        with col_p1:
            start_page = st.number_input("শুরুর পৃষ্ঠা", min_value=1, max_value=total_p, value=1)
        with col_p2:
            end_page = st.number_input(
                "শেষ পৃষ্ঠা", min_value=1, max_value=total_p, value=min(15, total_p)
            )

        extracted_slice = []
        for p in range(int(start_page), int(end_page) + 1):
            extracted_slice.append(f"--- পৃষ্ঠা {p} ---\n{st.session_state.pdf_pages.get(p, '')}")
        selected_context = "\n".join(extracted_slice)

        with st.expander("নির্বাচিত পৃষ্ঠার প্রিভিউ দেখুন"):
            st.text(selected_context[:1500] + ("..." if len(selected_context) > 1500 else ""))

    st.divider()
    st.markdown("### ⚡ ১-ক্লিক বোর্ড প্রশ্নপত্র")
    q_school = st.text_input("প্রতিষ্ঠানের নাম", value="StudyRoom Model High School")
    q_subject = st.text_input("বিষয়", value="উচ্চতর গণিত")
    q_code = st.text_input("বিষয় কোড", value="০২")
    q_chapter = st.text_input("অধ্যায়", value="১ম ও ২য় অধ্যায়")
    q_count = st.slider("প্রশ্ন সংখ্যা", min_value=5, max_value=30, value=30, step=5)

    if st.button("🚀 সরাসরি Word প্রশ্নপত্র তৈরি করুন", use_container_width=True):
        st.session_state.quick_prompt = (
            f"আমার আপলোড করা বইয়ের [{q_chapter}] থেকে ২-কলাম ফরম্যাটে {q_count}টি বহুনির্বাচনি প্রশ্ন তৈরি কর "
            f"create_board_exam_paper টুল দিয়ে Word ফাইল বানাও। "
            f"স্কুলের নাম: [{q_school}], বিষয়: [{q_subject}], বিষয় কোড: [{q_code}], "
            f"সময়: {q_count} মিনিট, পূর্ণমান: {q_count}। প্রশ্নে বহুপদী (i, ii, iii), উদ্দীপক ছক, চিত্র, নিচে OMR সারি এবং শেষে উত্তরমালা রাখবে।"
        )

    if st.button("🗑️ চ্যাট রিসেট করুন", use_container_width=True):
        st.session_state.messages = []
        st.session_state.message_files = {}
        st.session_state.pending_files = []
        st.rerun()


# ==========================================
# ৭. মেইন হেডার
# ==========================================
st.markdown('<div class="main-header">🤖 StudyRoom Agentic AI</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="sub-header">ভয়েস কমান্ড • ১-ক্লিক বোর্ড প্রশ্নপত্র (.docx) • অধ্যায়ভিত্তিক PDF রিডার • Excel • WhatsApp</div>',
    unsafe_allow_html=True,
)

# ==========================================
# ৮. পূর্ববর্তী চ্যাট ও ডাউনলোড বাটন রেন্ডারিং
# ==========================================
for idx, msg in enumerate(st.session_state.messages):
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

        # এই মেসেজের সাথে কোনো জেনারেটেড ফাইল যুক্ত থাকলে ডাউনলোড বাটন দেখানো
        if idx in st.session_state.message_files:
            for f_idx, f_obj in enumerate(st.session_state.message_files[idx]):
                st.download_button(
                    label=f_obj["label"],
                    data=f_obj["bytes"],
                    file_name=f_obj["filename"],
                    mime=f_obj["mime"],
                    key=f"dl_{idx}_{f_idx}_{f_obj['filename']}",
                    type="primary",
                )

        # অ্যাসিস্ট্যান্ট মেসেজের নিচে WhatsApp ও Read-Aloud অ্যাকশন
        if msg["role"] == "assistant":
            col_a1, col_a2 = st.columns([1, 4])
            with col_a1:
                wa_text = urllib.parse.quote(msg["content"][:1000])
                st.markdown(f"[📲 WhatsApp-এ পাঠান](https://wa.me/?text={wa_text})")
            with col_a2:
                if st.button("🔊 পড়ে শোনান", key=f"tts_{idx}"):
                    try:
                        tts = gTTS(text=msg["content"][:600], lang="bn")
                        audio_fp = io.BytesIO()
                        tts.write_to_fp(audio_fp)
                        audio_fp.seek(0)
                        st.audio(audio_fp, format="audio/mp3")
                    except Exception:
                        st.warning("অডিও তৈরি করা সম্ভব হয়নি।")


# ==========================================
# ৯. ইনপুট (ভয়েস + টেক্সট) ও এজেন্ট এক্সিকিউশন
# ==========================================
audio_val = st.audio_input("🎙️ ভয়েস কমান্ড দিন (ঐচ্ছিক)")
user_prompt = st.chat_input("আপনার নির্দেশ লিখুন (যেমন: ১ম ও ২য় অধ্যায় থেকে ৩০টি MCQ-এর Word ফাইল বানাও)...")

if "quick_prompt" in st.session_state and st.session_state.quick_prompt:
    user_prompt = st.session_state.quick_prompt
    st.session_state.quick_prompt = None

# ভয়েস ইনপুট থাকলে ট্রান্সক্রাইব করা
if audio_val is not None and not user_prompt:
    with st.spinner("ভয়েস কমান্ড প্রসেস হচ্ছে..."):
        audio_bytes = audio_val.getvalue()
        tr_res = client.models.generate_content(
            model=MODEL_ID,
            contents=[
                "এই অডিওতে যা বলা হয়েছে তা হুবহু বাংলা টেক্সটে লিখে দাও, কোনো বাড়তি কথা লিখবে না।",
                types.Part.from_bytes(data=audio_bytes, mime_type="audio/wav"),
            ],
        )
        if tr_res.text:
            user_prompt = tr_res.text.strip()

if user_prompt:
    # ইউজার মেসেজ প্রদর্শন ও সংরক্ষণ
    st.session_state.messages.append({"role": "user", "content": user_prompt})
    with st.chat_message("user"):
        st.markdown(user_prompt)

    # পেন্ডিং ফাইল বাফার পরিষ্কার করা
    st.session_state.pending_files = []

    system_instruction = f"""
তুমি StudyRoom Agentic AI — বাংলাদেশের মাধ্যমিক ও উচ্চমাধ্যমিক বোর্ড পরীক্ষার মানসম্পন্ন প্রশ্নপ্রণেতা ও শিক্ষা সহকারী।
গুরুত্বপূর্ণ নিয়মাবলি:
১. ইউজার যখন Word (.docx) প্রশ্নপত্র তৈরি করতে বলবে, তখন অবশ্যই `create_board_exam_paper` টুলটি কল করবে। কখনোই টুল কল না করে বানিয়ে বলবে না যে ফাইল তৈরি হয়েছে।
২. ইউজার যখন Excel (.xlsx) ফাইল চাইবে, তখন অবশ্যই `export_questions_excel` টুলটি কল করবে।
৩. প্রতিটি প্রশ্নে সঠিক বাংলা বানান ও পরিষ্কার গাণিতিক চিহ্ন ব্যবহার করবে (raw LaTeX $ চিহ্ন এড়িয়ে চলবে)।
৪. প্রশ্নের ধরনে বৈচিত্র্য রাখবে: সাধারণ বহুনির্বাচনি, বহুপদী সমাপ্তিসূচক (statements: ["i. ...", "ii. ...", "iii. ..."]), এবং অভিন্ন তথ্যভিত্তিক/উদ্দীপকভিত্তিক প্রশ্ন (stem, table_data বা diagram_spec সহ)।
৫. নিচে আপলোড করা বইয়ের নির্বাচিত পৃষ্ঠার বিষয়বস্তু দেওয়া হলো। প্রাসঙ্গিক হলে এখান থেকেই প্রশ্ন তৈরি করবে:

[আপলোডকৃত বইয়ের কনটেক্সট]
{selected_context[:25000] if selected_context else "কোনো PDF নির্বাচিত নেই; বিষয় ও অধ্যায়ের নাম অনুযায়ী জাতীয় শিক্ষাক্রম ও পাঠ্যপুস্তক বোর্ড (NCTB) সিলেবাস অনুসরণ করে প্রশ্ন তৈরি করো।"}
"""

    with st.chat_message("assistant"):
        with st.spinner("প্রশ্নপত্র ও ফাইল তৈরি হচ্ছে..."):
            try:
                response = client.models.generate_content(
                    model=MODEL_ID,
                    contents=user_prompt,
                    config=types.GenerateContentConfig(
                        system_instruction=system_instruction,
                        tools=[create_board_exam_paper, export_questions_excel],
                        temperature=0.4,
                    ),
                )
                reply_text = response.text or "কাজটি সম্পন্ন হয়েছে।"
            except Exception as e:
                reply_text = f"দুঃখিত, প্রক্রিয়াকরণে একটি সমস্যা হয়েছে: {str(e)}"

            st.markdown(reply_text)

            # মেসেজ সংরক্ষণ ও জেনারেটেড ফাইল বাইন্ড করা
            st.session_state.messages.append({"role": "assistant", "content": reply_text})
            new_msg_idx = len(st.session_state.messages) - 1

            if st.session_state.pending_files:
                st.session_state.message_files[new_msg_idx] = list(st.session_state.pending_files)
                for f_idx, f_obj in enumerate(st.session_state.message_files[new_msg_idx]):
                    st.download_button(
                        label=f_obj["label"],
                        data=f_obj["bytes"],
                        file_name=f_obj["filename"],
                        mime=f_obj["mime"],
                        key=f"dl_live_{new_msg_idx}_{f_idx}_{f_obj['filename']}",
                        type="primary",
                    )
                st.session_state.pending_files = []