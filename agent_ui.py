import hashlib
import io
import json
import math
import os
import re
import time
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import streamlit as st
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from dotenv import load_dotenv
from pypdf import PdfReader
from google import genai
from google.genai import types, errors

st.set_page_config(page_title="StudyRoom Agentic AI", page_icon="🤖", layout="wide")

NOTES_FILE = "study_notes.json"

def get_api_key() -> str:
    """Streamlit Cloud Secrets অথবা লোকাল .env ফাইল থেকে নিরাপদভাবে API Key সংগ্রহ করে।"""
    try:
        if "GEMINI_API_KEY" in st.secrets:
            return st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass
    load_dotenv()
    return os.getenv("GEMINI_API_KEY", "")

def load_notes() -> dict:
    if not os.path.exists(NOTES_FILE):
        default_notes = {
            "সংবিধান": "বাংলাদেশের সংবিধান ১৯৭২ সালের ৪ নভেম্বর গণপরিষদে গৃহীত হয় এবং ১৬ ডিসেম্বর কার্যকর হয়।",
            "চাহিদা বিধি": "অন্যান্য অবস্থা অপরিবর্তিত থাকলে কোনো দ্রব্যের দাম বাড়লে চাহিদা কমে এবং দাম কমলে চাহিদা বাড়ে।"
        }
        with open(NOTES_FILE, "w", encoding="utf-8") as f:
            json.dump(default_notes, f, ensure_ascii=False, indent=2)
        return default_notes
    with open(NOTES_FILE, "r", encoding="utf-8") as f:
        return json.load(f)

def log_tool(msg: str):
    if "current_tools" in st.session_state:
        st.session_state.current_tools.append(msg)

def extract_document_text(uploaded_file, client) -> tuple[str, str]:
    """সাধারণ টেক্সট PDF/Word এবং স্ক্যান করা ছবি-ভিত্তিক PDF উভয়ই পড়তে পারে।"""
    file_bytes = uploaded_file.read()
    name = uploaded_file.name.lower()
    text_parts = []

    if name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(file_bytes))
        for i, page in enumerate(reader.pages):
            page_text = page.extract_text() or ""
            if page_text.strip():
                text_parts.append(f"--- পৃষ্ঠা {i + 1} ---\n{page_text}")

        full_text = "\n\n".join(text_parts).strip()
        if len(full_text) >= 20:
            return full_text[:30000], "টেক্সট PDF"

        for attempt in range(1, 4):
            try:
                g_file = client.files.upload(
                    file=io.BytesIO(file_bytes),
                    config={"mime_type": "application/pdf"},
                )
                res = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=[
                        g_file,
                        "এই স্ক্যান করা PDF ডকুমেন্টের সব লেখা, শিরোনাম, সংখ্যা ও টেবিলের তথ্য নির্ভুলভাবে টেক্সট আকারে বের করে দাও।"
                    ],
                )
                ocr_text = (res.text or "").strip()
                return ocr_text[:30000], "স্ক্যানড PDF (Vision OCR)"
            except errors.ServerError:
                if attempt < 3:
                    time.sleep(2)
                else:
                    return "", "সার্ভার ব্যস্ত থাকায় OCR ব্যর্থ হয়েছে"
            except Exception as e:
                return "", f"ত্রুটি: {str(e)}"

    elif name.endswith(".docx"):
        doc = Document(io.BytesIO(file_bytes))
        for para in doc.paragraphs:
            if para.text.strip():
                text_parts.append(para.text)
        return "\n\n".join(text_parts)[:30000], "Word ডকুমেন্ট"

    return "", "অসমর্থিত ফাইল"

# --- এজেন্টের কাস্টম টুলসমূহ ---

def save_study_note(topic: str, content: str) -> str:
    """নতুন কোনো বিষয় বা টপিকের নোট স্থায়ীভাবে ফাইলে সংরক্ষণ করে।"""
    log_tool(f"💾 সংরক্ষণ টুল: '{topic}' বিষয়ের নোট স্থায়ী মেমোরিতে সেভ করা হয়েছে")
    notes = load_notes()
    notes[topic] = content
    with open(NOTES_FILE, "w", encoding="utf-8") as f:
        json.dump(notes, f, ensure_ascii=False, indent=2)
    return f"'{topic}' বিষয়ের নোটটি সফলভাবে সংরক্ষণ করা হয়েছে।"

def search_study_notes(topic: str) -> str:
    """নির্দিষ্ট কোনো বিষয় বা টপিকের ওপর সংরক্ষিত নোট খুঁজে বের করে।"""
    log_tool(f"🔍 নোট অনুসন্ধান টুল: '{topic}' বিষয়ে সংরক্ষিত নোট খোঁজা হয়েছে")
    notes = load_notes()
    for key, value in notes.items():
        if topic.lower() in key.lower() or key.lower() in topic.lower():
            return f"{key}: {value}"
    return f"'{topic}' বিষয়ে কোনো সংরক্ষিত নোট পাওয়া যায়নি।"

def calculate_mcq_score(correct: int, wrong: int) -> float:
    """সঠিক ও ভুল উত্তরের সংখ্যা থেকে নেগেটিভ মার্কিংসহ (প্রতি ভুলে ০.৫০ কাটা) মোট নম্বর হিসাব করে।"""
    log_tool(f"🧮 ক্যালকুলেটর টুল: সঠিক {correct}, ভুল {wrong}-এর নম্বর হিসাব করা হয়েছে")
    return (correct * 1.0) - (wrong * 0.50)

def read_uploaded_document() -> str:
    """ব্যবহারকারীর আপলোড করা PDF বা Word ডকুমেন্টের ভেতরের সম্পূর্ণ লেখা পড়ে আনে।"""
    doc_name = st.session_state.get("uploaded_doc_name", "")
    doc_text = st.session_state.get("uploaded_doc_text", "")
    if not doc_name:
        return "বর্তমানে কোনো PDF বা Word ফাইল আপলোড করা নেই। ব্যবহারকারীকে বাম পাশের সাইডবার থেকে ফাইল আপলোড করতে বলো।"
    if not doc_text:
        return f"'{doc_name}' ফাইলটি আপলোড করা হয়েছে, কিন্তু এর ভেতর থেকে কোনো পাঠযোগ্য লেখা উদ্ধার করা যায়নি।"
    log_tool(f"📄 ডকুমেন্ট রিডার টুল: '{doc_name}' ফাইলটি পড়া হয়েছে")
    return f"ফাইলের নাম: {doc_name}\n\nবিষয়বস্তু:\n{doc_text}"

def generate_diagram(matplotlib_code: str, filename: str = "diagram.png") -> str:
    """Python matplotlib কোড চালিয়ে জ্যামিতিক চিত্র (ত্রিভুজ, বৃত্ত, কোণ) বা লেখচিত্র/গ্রাফ তৈরি করে।
    নিয়ম:
    1. চিত্রের ভেতরের সব লেবেল ও শিরোনাম ইংরেজিতে লিখবে (যেমন: A, B, C, Triangle ABC) যাতে ফন্ট ভেঙে না যায়।
    2. কোডের ভেতর plt.show() লিখবে না।
    3. জ্যামিতির ক্ষেত্রে ax.axis('equal') ও ax.axis('off') ব্যবহার করবে।
    """
    clean_name = re.sub(r'[^\w\-_\.]', '_', filename).strip()
    if not clean_name.endswith(".png"):
        clean_name += ".png"

    plt.close("all")
    fig, ax = plt.subplots(figsize=(6, 4), dpi=150)
    safe_globals = {"plt": plt, "math": math, "__builtins__": __builtins__}
    safe_locals = {"fig": fig, "ax": ax}

    try:
        exec(matplotlib_code, safe_globals, safe_locals)
        plt.tight_layout()
        plt.savefig(clean_name, bbox_inches="tight", dpi=150)
        plt.close("all")

        log_tool(f"🎨 চিত্র অঙ্কন টুল: '{clean_name}' ডায়াগ্রামটি আঁকা হয়েছে")
        if "current_images" in st.session_state:
            st.session_state.current_images.append(clean_name)
        st.session_state["latest_image"] = clean_name
        return f"'{clean_name}' চিত্রটি সফলভাবে আঁকা হয়েছে এবং ব্যবহারকারীর স্ক্রিনে প্রদর্শিত হচ্ছে।"
    except Exception as e:
        plt.close("all")
        return f"চিত্র আঁকার কোডে ত্রুটি হয়েছে: {str(e)}। কোডটি সংশোধন করে আবার generate_diagram টুল চালাও।"

def export_to_word(filename: str, title: str, content: str) -> str:
    """যেকোনো নোট, সারসংক্ষেপ বা প্রশ্নোত্তর একটি ফরম্যাট করা Microsoft Word (.docx) ফাইলে তৈরি ও সংরক্ষণ করে।"""
    clean_name = re.sub(r'[^\w\-_\. ]', '_', filename).strip()
    if not clean_name.endswith(".docx"):
        clean_name += ".docx"
    log_tool(f"📝 Word এক্সপোর্ট টুল: '{clean_name}' ফাইলটি তৈরি করা হয়েছে")

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Kalpurush"
    style.font.size = Pt(12)

    heading = doc.add_heading(title, level=1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for line in content.split("\n"):
        text_line = line.strip()
        if text_line:
            p = doc.add_paragraph(text_line)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.0

    latest_img = st.session_state.get("latest_image")
    if latest_img and os.path.exists(latest_img):
        doc.add_picture(latest_img, width=Inches(4.5))

    doc.save(clean_name)
    st.session_state["latest_docx"] = clean_name
    if "current_docx" in st.session_state:
        st.session_state.current_docx.append(clean_name)
    return f"'{clean_name}' নামে Word ফাইলটি তৈরি হয়েছে। চ্যাট উত্তরের নিচে এবং সাইডবারে ডাউনলোড বাটন যুক্ত করা হয়েছে।"

def search_live_web(query: str) -> str:
    """সাম্প্রতিক ঘটনা, সাধারণ জ্ঞান বা ইন্টারনেট থেকে যেকোনো লাইভ তথ্য খুঁজে বের করে।"""
    log_tool(f"🌐 লাইভ ওয়েব সার্চ টুল: '{query}' বিষয়ে গুগলে অনুসন্ধান করা হয়েছে")
    client = st.session_state.client
    for attempt in range(1, 4):
        try:
            res = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=f"নিচের বিষয়ে নির্ভরযোগ্য ও সাম্প্রতিক তথ্য সংক্ষেপে দাও: {query}",
                config=types.GenerateContentConfig(
                    tools=[types.Tool(google_search=types.GoogleSearch())],
                    temperature=0.2,
                ),
            )
            output = res.text or "কোনো তথ্য পাওয়া যায়নি।"
            sources = []
            if res.candidates and getattr(res.candidates[0], "grounding_metadata", None):
                chunks = getattr(res.candidates[0].grounding_metadata, "grounding_chunks", None) or []
                for ch in chunks[:3]:
                    web_info = getattr(ch, "web", None)
                    if web_info and getattr(web_info, "uri", None):
                        title = getattr(web_info, "title", "সূত্র")
                        sources.append(f"- [{title}]({web_info.uri})")
            if sources:
                output += "\n\n**তথ্যসূত্র:**\n" + "\n".join(sources)
            return output
        except errors.ServerError:
            if attempt < 3:
                time.sleep(2)
            else:
                return "ওয়েব সার্চ সার্ভার সাময়িকভাবে ব্যস্ত আছে।"

agent_instruction = """
তুমি একজন বুদ্ধিমান শিক্ষা ও গবেষণা সহকারী এজেন্ট (StudyRoom Agent)।
ব্যবহারকারী তোমাকে লিখে অথবা সরাসরি ভয়েস রেকর্ডিংয়ের মাধ্যমে নির্দেশ দিতে পারেন।
তোমার কাছে ৭টি বিশেষ টুল রয়েছে:
1. 'read_uploaded_document': ব্যবহারকারীর আপলোড করা PDF বা Word ফাইল পড়তে।
2. 'generate_diagram': জ্যামিতিক চিত্র (ত্রিভুজ, বৃত্ত, কোণ) বা অর্থনীতির লেখচিত্র আঁকতে। ব্যবহারকারী 'ছবিসহ' বা 'চিত্রসহ' উত্তর চাইলে অবশ্যই এই টুল ব্যবহার করে চিত্র আঁকবে।
3. 'save_study_note': কোনো তথ্য স্থায়ী মেমোরিতে সেভ করতে।
4. 'search_study_notes': নিজের সংরক্ষিত নোট খুঁজতে।
5. 'export_to_word': তৈরি করা নোট, সমাধান বা ডকুমেন্টের লেখা Word (.docx) ফাইলে রূপান্তর করতে।
6. 'search_live_web': সাম্প্রতিক তথ্যের জন্য ইন্টারনেটে সার্চ করতে।
7. 'calculate_mcq_score': নেগেটিভ মার্কিংসহ MCQ পরীক্ষার নম্বর হিসাব করতে।

গাণিতিক প্রতীক লেখার সময় অবশ্যই '$...$' (যেমন $\\triangle ABC$) ব্যবহার করবে।
"""

# API Key যাচাই ও ক্লায়েন্ট সেটআপ
api_key = get_api_key()
if not api_key:
    st.error("⚠️ GEMINI_API_KEY পাওয়া যায়নি! লোকাল কম্পিউটারে `.env` ফাইলে অথবা Streamlit Cloud-এর Settings → Secrets-এ `GEMINI_API_KEY` যুক্ত করুন।")
    st.stop()

if "client" not in st.session_state:
    st.session_state.client = genai.Client(api_key=api_key)

if "chat" not in st.session_state:
    st.session_state.chat = st.session_state.client.chats.create(
        model="gemini-3.5-flash-lite",
        config=types.GenerateContentConfig(
            system_instruction=agent_instruction,
            tools=[
                save_study_note,
                search_study_notes,
                calculate_mcq_score,
                read_uploaded_document,
                generate_diagram,
                export_to_word,
                search_live_web,
            ],
            temperature=0.2,
        ),
    )

if "messages" not in st.session_state:
    st.session_state.messages = []

def run_agent_turn(payload, display_user_text: str):
    """টেক্সট বা ভয়েস উভয় ইনপুট প্রক্রিয়াকরণ ও উত্তর প্রদর্শনের সাধারণ ফাংশন।"""
    st.session_state.messages.append({"role": "user", "content": display_user_text})
    with st.chat_message("user"):
        st.markdown(display_user_text)

    with st.chat_message("assistant"):
        st.session_state.current_tools = []
        st.session_state.current_images = []
        st.session_state.current_docx = []
        with st.spinner("এজেন্ট আপনার নির্দেশ বুঝছে ও প্রয়োজনীয় টুল চালাচ্ছে..."):
            reply = ""
            for attempt in range(1, 4):
                try:
                    response = st.session_state.chat.send_message(payload)
                    reply = response.text
                    break
                except errors.ServerError:
                    if attempt < 3:
                        time.sleep(2)
                    else:
                        reply = "⚠️ সার্ভার সাময়িকভাবে অতিরিক্ত ব্যস্ত আছে। কয়েক সেকেন্ড পর আবার চেষ্টা করুন।"

        used_tools = list(st.session_state.current_tools)
        drawn_images = list(st.session_state.current_images)
        created_docx = list(st.session_state.current_docx)

        for t in used_tools:
            st.info(t)
        for img_path in drawn_images:
            if os.path.exists(img_path):
                st.image(img_path, width=480)

        st.markdown(reply)
        for d_idx, doc_path in enumerate(created_docx):
            if os.path.exists(doc_path):
                with open(doc_path, "rb") as f:
                    st.download_button(
                        label=f"📥 Word ফাইল ডাউনলোড করুন ({doc_path})",
                        data=f.read(),
                        file_name=doc_path,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"live_dl_{len(st.session_state.messages)}_{d_idx}_{doc_path}",
                    )

        st.session_state.messages.append({
            "role": "assistant",
            "content": reply,
            "tools": used_tools,
            "images": drawn_images,
            "docx_files": created_docx,
        })

        if any("সংরক্ষণ টুল" in t or "Word এক্সপোর্ট টুল" in t for t in used_tools):
            st.rerun()

# --- বাম পাশের সাইডবার ---
with st.sidebar:
    st.header("📂 ডকুমেন্ট ও ফাইল টুল")
    uploaded_file = st.file_uploader("PDF বা Word ফাইল আপলোড করুন", type=["pdf", "docx"])
    if uploaded_file is not None:
        if st.session_state.get("uploaded_doc_name") != uploaded_file.name:
            with st.spinner("ফাইল প্রসেস হচ্ছে (স্ক্যানড PDF হলে Vision OCR চলবে)..."):
                extracted, mode = extract_document_text(uploaded_file, st.session_state.client)
                st.session_state["uploaded_doc_name"] = uploaded_file.name
                st.session_state["uploaded_doc_text"] = extracted
                st.session_state["uploaded_doc_mode"] = mode

        char_count = len(st.session_state.get("uploaded_doc_text", ""))
        doc_mode = st.session_state.get("uploaded_doc_mode", "")
        if char_count > 0:
            st.success(f"লোড হয়েছে: {uploaded_file.name} ({char_count} অক্ষর • {doc_mode})")
        else:
            st.warning(f"ফাইল লোড হয়েছে, তবে লেখা পড়া যায়নি ({doc_mode})")

    if st.session_state.get("latest_docx") and os.path.exists(st.session_state["latest_docx"]):
        docx_path = st.session_state["latest_docx"]
        with open(docx_path, "rb") as f:
            st.download_button(
                label=f"📥 ডাউনলোড: {docx_path}",
                data=f.read(),
                file_name=docx_path,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                key="sidebar_docx_dl",
                use_container_width=True,
            )

    st.divider()
    st.header("🧠 এজেন্টের স্থায়ী মেমোরি")
    saved_notes = load_notes()
    for k, v in saved_notes.items():
        with st.expander(f"📌 {k}"):
            st.write(v)

    st.divider()
    if st.button("🔄 নতুন সেশন শুরু করুন", use_container_width=True):
        st.session_state.messages = []
        for key in ["chat", "uploaded_doc_name", "uploaded_doc_text", "uploaded_doc_mode", "latest_image"]:
            st.session_state.pop(key, None)
        st.rerun()

# --- মূল চ্যাট ইন্টারফেস ---
st.title("🤖 StudyRoom Agentic AI")
st.caption("ভয়েস কমান্ড • ডকুমেন্ট বিশ্লেষণ (OCR) • জ্যামিতিক চিত্র অঙ্কন • Word এক্সপোর্ট • লাইভ ওয়েব সার্চ")

for idx, msg in enumerate(st.session_state.messages):
    with st.chat_message(msg["role"]):
        for t in msg.get("tools", []):
            st.info(t)
        for img_path in msg.get("images", []):
            if os.path.exists(img_path):
                st.image(img_path, width=480)
        st.markdown(msg["content"])
        for d_idx, doc_path in enumerate(msg.get("docx_files", [])):
            if os.path.exists(doc_path):
                with open(doc_path, "rb") as f:
                    st.download_button(
                        label=f"📥 Word ফাইল ডাউনলোড করুন ({doc_path})",
                        data=f.read(),
                        file_name=doc_path,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        key=f"chat_dl_{idx}_{d_idx}_{doc_path}",
                    )

# --- নিচের পিন করা ইনপুট বার (ভয়েস + টেক্সট একসাথে) ---
with st._bottom:
    audio_value = st.audio_input("🎙️ ভয়েস কমান্ড (মাইক্রোফোনে ক্লিক করে কথা বলুন)", label_visibility="collapsed")
    prompt = st.chat_input("লিখে বা উপরের মাইক্রোফোনে কথা বলে নির্দেশ দিন...")

# ১. ভয়েস কমান্ড প্রসেসিং
if audio_value is not None:
    audio_bytes = audio_value.getvalue()
    audio_hash = hashlib.md5(audio_bytes).hexdigest()
    if audio_bytes and st.session_state.get("last_audio_hash") != audio_hash:
        st.session_state["last_audio_hash"] = audio_hash
        voice_payload = [
            types.Part.from_bytes(data=audio_bytes, mime_type="audio/wav"),
            "ব্যবহারকারীর এই অডিও নির্দেশনাটি শোনো। তিনি কী জানতে চেয়েছেন বা কী কাজ করতে বলেছেন তা বুঝে প্রয়োজনীয় টুল চালিয়ে বাংলায় উত্তর দাও। উত্তরের শুরুতে এক লাইনে উল্লেখ করো তুমি কী নির্দেশ শুনেছ।"
        ]
        run_agent_turn(voice_payload, "🎙️ *[ভয়েস কমান্ড পাঠানো হয়েছে]*")

# ২. লিখিত চ্যাট ইনপুট প্রসেসিং
if prompt:
    run_agent_turn(prompt, prompt)