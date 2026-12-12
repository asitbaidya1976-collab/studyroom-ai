import asyncio
import concurrent.futures
from datetime import datetime
from email.message import EmailMessage
import inspect
import io
import json
import math
import os
import re
import smtplib
import time
import urllib.parse
import urllib.request
import edge_tts
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from dotenv import load_dotenv
from pypdf import PdfReader
from google import genai
from google.genai import types, errors

st.set_page_config(
    page_title="StudyRoom Agentic AI",
    page_icon="🤖",
    layout="wide",
)

# --- চ্যাট এলাকা ও নিচের পিল বক্সকে ছোট করে মাঝ বরাবর রাখার CSS ---
st.markdown(
    """
    <style>
    [data-testid="stMainBlockContainer"] {
        max-width: 780px !important;
        margin-left: auto !important;
        margin-right: auto !important;
        padding-top: 2rem !important;
    }
    [data-testid="stBottomBlockContainer"] {
        max-width: 720px !important;
        margin-left: auto !important;
        margin-right: auto !important;
        padding-left: 1rem !important;
        padding-right: 1rem !important;
    }
    [data-testid="stChatInput"] {
        max-width: 680px !important;
        margin-left: auto !important;
        margin-right: auto !important;
    }
    [data-testid="stChatInput"] > div {
        border-radius: 28px !important;
        border: 1px solid rgba(128, 128, 128, 0.32) !important;
        box-shadow: 0 2px 12px rgba(0, 0, 0, 0.08) !important;
        padding-left: 6px !important;
        padding-right: 6px !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

NOTES_FILE = "study_notes.json"
load_dotenv()


def get_secret(key_name: str) -> str:
    """Streamlit Cloud Secrets বা .env থেকে নিরাপদে তথ্য আনে।"""
    try:
        if key_name in st.secrets:
            return str(st.secrets[key_name]).strip()
    except Exception:
        pass
    return os.getenv(key_name, "").strip()


def load_notes() -> dict:
    if not os.path.exists(NOTES_FILE):
        default_notes = {
            "সংবিধান": (
                "বাংলাদেশের সংবিধান ১৯৭২ সালের ৪ নভেম্বর "
                "গণপরিষদে গৃহীত হয় এবং ১৬ ডিসেম্বর কার্যকর হয়।"
            ),
            "চাহিদা বিধি": (
                "অন্যান্য অবস্থা অপরিবর্তিত থাকলে কোনো দ্রব্যের "
                "দাম বাড়লে চাহিদা কমে এবং দাম কমলে চাহিদা বাড়ে।"
            ),
        }
        with open(NOTES_FILE, "w", encoding="utf-8") as f:
            json.dump(default_notes, f, ensure_ascii=False, indent=2)
        return default_notes
    with open(NOTES_FILE, "r", encoding="utf-8") as f:
        return json.load(f)


def log_tool(msg: str):
    if "current_tools" in st.session_state:
        st.session_state.current_tools.append(msg)


# --- ইউটিউব গান অনুসন্ধান ও প্লেয়ার ফাংশন ---

def _find_youtube_video(query: str) -> tuple[str | None, str]:
    """ইউটিউব থেকে গানের Video ID ও শিরোনাম খুঁজে বের করে।"""
    q_lower = query.lower()
    search_term = (
        query
        if ("song" in q_lower or "music" in q_lower or "গান" in query)
        else f"{query} song"
    )
    encoded_q = urllib.parse.quote(search_term)
    search_url = f"https://www.youtube.com/results?search_query={encoded_q}"

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        ),
        "Accept-Language": "en-US,en;q=0.9",
        "Cookie": "CONSENT=YES+1",
    }

    try:
        req = urllib.request.Request(search_url, headers=headers)
        with urllib.request.urlopen(req, timeout=12) as resp:
            html = resp.read().decode("utf-8", errors="ignore")

        match = re.search(r"var ytInitialData = (\{.*?\});</script>", html)
        if match:
            data = json.loads(match.group(1))
            sections = (
                data.get("contents", {})
                .get("twoColumnSearchResultsRenderer", {})
                .get("primaryContents", {})
                .get("sectionListRenderer", {})
                .get("contents", [])
            )
            for section in sections:
                items = (
                    section.get("itemSectionRenderer", {}).get("contents", [])
                )
                for item in items:
                    vr = item.get("videoRenderer")
                    if vr and vr.get("videoId"):
                        vid = vr["videoId"]
                        runs = vr.get("title", {}).get("runs", [])
                        vtitle = (
                            runs[0].get("text", query) if runs else query
                        )
                        return vid, vtitle

        id_match = re.search(r'"videoId":"([a-zA-Z0-9_-]{11})"', html)
        if id_match:
            return id_match.group(1), query
    except Exception:
        pass

    # ব্যাকআপ: Google Search Grounding দিয়ে ইউটিউব লিংক খোঁজা
    try:
        client = st.session_state.client
        res = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=f"Find one YouTube watch URL for: {search_term}",
            config=types.GenerateContentConfig(
                tools=[types.Tool(google_search=types.GoogleSearch())],
                temperature=0.1,
            ),
        )
        raw = res.text or ""
        url_match = re.search(
            r"(?:youtube\.com/watch\?v=|youtu\.be/)([a-zA-Z0-9_-]{11})",
            raw,
        )
        if url_match:
            return url_match.group(1), query
    except Exception:
        pass

    return None, query


def render_video_players(video_list: list, autoplay: bool = False):
    video_params = inspect.signature(st.video).parameters
    kwargs = {}
    if autoplay and "autoplay" in video_params:
        kwargs["autoplay"] = True

    for vid_item in video_list:
        url = vid_item.get("url", "")
        title = vid_item.get("title", "YouTube Song")
        if url:
            st.caption(f"🎶 **{title}** — [YouTube-এ সরাসরি খুলুন]({url})")
            st.video(url, **kwargs)


# --- এজেন্টের কাস্টম টুলসমূহ ---

def play_youtube_song(song_query: str) -> str:
    """ব্যবহারকারী ইউটিউব থেকে কোনো গান, গজল, সুর বা ভিডিও চালাতে বা
    শোনাতে বললে ইউটিউব থেকে গানটি খুঁজে চ্যাট স্ক্রিনে চালিয়ে দেয়।
    """
    vid, vtitle = _find_youtube_video(song_query)
    if not vid:
        return (
            f"দুঃখিত, '{song_query}' গানটি ইউটিউবে খুঁজে পাওয়া যায়নি। "
            "গানের বা শিল্পীর নাম আরেকটু স্পষ্ট করে বলুন।"
        )

    yt_url = f"https://www.youtube.com/watch?v={vid}"
    log_tool(f"🎵 ইউটিউব প্লেয়ার টুল: '{vtitle}' চালানো হচ্ছে")
    if "current_videos" in st.session_state:
        st.session_state.current_videos.append(
            {"url": yt_url, "title": vtitle}
        )
    return (
        f"'{vtitle}' গানটি ইউটিউব প্লেয়ারে চালু করা হয়েছে ({yt_url})। "
        "ব্যবহারকারীকে সংক্ষেপে জানাও গানটি চালানো হচ্ছে। "
        "এই উত্তরের সাথে read_aloud টুল চালাবে না যাতে গানের শব্দের সাথে মিশে না যায়।"
    )


def clean_text_for_speech(raw_text: str) -> str:
    """উচ্চারণের সুবিধার্থে মার্কডাউন ও URL পরিষ্কার করে।"""
    text = re.sub(r"```[\s\S]*?```", " কোড স্ক্রিনে দেওয়া হয়েছে। ", raw_text)
    text = re.sub(r"\[([^\]]+)\]\([^\)]+\)", r"\1", text)
    text = re.sub(r"https?://\S+", "", text)
    text = re.sub(r"[*#`$>_~]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text[:1500]


async def _synthesize_edge_tts(text: str, voice: str, out_path: str):
    communicate = edge_tts.Communicate(text, voice)
    await communicate.save(out_path)


def generate_voice_reply(text: str, voice: str) -> bytes | None:
    """বাংলা টেক্সটকে প্রাকৃতিক কণ্ঠস্বরে (MP3) রূপান্তর করে।"""
    clean_txt = clean_text_for_speech(text)
    if not clean_txt:
        return None
    tmp_mp3 = f"tts_{int(time.time() * 1000)}.mp3"
    try:
        try:
            loop = asyncio.get_running_loop()
        except RuntimeError:
            loop = None

        if loop and loop.is_running():
            with concurrent.futures.ThreadPoolExecutor() as pool:
                pool.submit(
                    asyncio.run,
                    _synthesize_edge_tts(clean_txt, voice, tmp_mp3),
                ).result(timeout=20)
        else:
            asyncio.run(_synthesize_edge_tts(clean_txt, voice, tmp_mp3))

        if os.path.exists(tmp_mp3):
            with open(tmp_mp3, "rb") as f:
                audio_data = f.read()
            os.remove(tmp_mp3)
            return audio_data
    except Exception:
        if os.path.exists(tmp_mp3):
            os.remove(tmp_mp3)
    return None


def render_audio_player(audio_bytes: bytes, autoplay: bool = False):
    audio_params = inspect.signature(st.audio).parameters
    kwargs = {"format": "audio/mp3"}
    if autoplay and "autoplay" in audio_params:
        kwargs["autoplay"] = True
    st.audio(audio_bytes, **kwargs)


def get_last_assistant_text() -> str:
    """চ্যাট ইতিহাস থেকে এজেন্টের সর্বশেষ লিখিত উত্তরটি খুঁজে আনে।"""
    for m in reversed(st.session_state.get("messages", [])):
        if m.get("role") == "assistant" and m.get("content"):
            return m["content"]
    return ""


def is_read_aloud_command(text: str) -> bool:
    """লিখিত বার্তাটি সরাসরি 'যা লেখা হয়েছে তা পড়' জাতীয় কি না যাচাই করে।"""
    normalized = text.strip().lower()
    triggers = [
        "যা লেখা হয়েছে তা পড়",
        "যা লেখা হয়েছে তা পড়",
        "যা লেখা আছে তা পড়",
        "যা লেখা আছে তা পড়",
        "লেখাটি পড়",
        "লেখাটি পড়",
        "পড়ে শোনাও",
        "পড়ে শোনাও",
        "read what is written",
        "read it aloud",
        "read aloud",
    ]
    return any(t in normalized for t in triggers) and len(normalized) < 60


def extract_document_text(uploaded_file, client) -> tuple[str, str]:
    """টেক্সট PDF/Word এবং স্ক্যান করা PDF উভয়ই পড়তে পারে।"""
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

        ocr_prompt = (
            "এই স্ক্যান করা PDF ডকুমেন্টের সব লেখা, শিরোনাম, "
            "সংখ্যা ও টেবিলের তথ্য নির্ভুলভাবে টেক্সট আকারে বের করে দাও।"
        )
        for attempt in range(1, 4):
            try:
                g_file = client.files.upload(
                    file=io.BytesIO(file_bytes),
                    config={"mime_type": "application/pdf"},
                )
                res = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=[g_file, ocr_prompt],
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


def read_aloud(text_to_read: str = "") -> str:
    """ব্যবহারকারী যখন 'যা লেখা হয়েছে তা পড়' বা 'পড়ে শোনাও' বলেন,
    তখন লেখাটি বাংলা কণ্ঠে পড়ে শোনানো হয়।
    """
    target_text = (text_to_read or "").strip()
    if not target_text:
        target_text = get_last_assistant_text()

    if not target_text:
        return "পড়ে শোনানোর মতো কোনো লেখা এখনো স্ক্রিনে নেই।"

    voice = st.session_state.get("selected_voice", "bn-BD-NabanitaNeural")
    audio_data = generate_voice_reply(target_text, voice)
    if audio_data:
        st.session_state["current_tts_bytes"] = audio_data
        log_tool("🔊 ভয়েস রিডার টুল: লেখাটি পড়ে শোনানো হচ্ছে")
        return (
            "লেখাটি অডিও আকারে প্লে করা হয়েছে। "
            "উত্তরে পুরো লেখাটি আবার লেখার দরকার নেই।"
        )
    return "অডিও তৈরি করতে সাময়িক সমস্যা হয়েছে।"


def draft_and_send_email(
    recipient_email: str,
    subject: str,
    body: str,
    confirm_send: bool = False,
) -> str:
    """ইমেল লেখে (confirm_send=False) এবং ব্যবহারকারীর সম্মতি পেলে
    Gmail SMTP দিয়ে সরাসরি ইমেল পাঠিয়ে দেয় (confirm_send=True)।
    """
    draft_info = {
        "to": recipient_email.strip(),
        "subject": subject.strip(),
        "body": body.strip(),
        "sent": False,
    }

    if not confirm_send:
        log_tool(
            f"✉️ ইমেল খসড়া টুল: '{recipient_email}'-এর জন্য ইমেল সাজানো হয়েছে"
        )
        if "current_emails" in st.session_state:
            st.session_state.current_emails.append(draft_info)
        return (
            "ইমেলের খসড়া (Draft) প্রস্তুত করে স্ক্রিনে দেখানো হয়েছে। "
            "এখন ব্যবহারকারীকে জিজ্ঞাসা করো তিনি ইমেলটি পাঠাতে চান কি না। "
            "তিনি হ্যাঁ বললে confirm_send=True দিয়ে আবার এই টুল চালাবে।"
        )

    gmail_user = get_secret("GMAIL_USER")
    gmail_pass = get_secret("GMAIL_APP_PASSWORD").replace(" ", "")

    if not gmail_user or not gmail_pass:
        if "current_emails" in st.session_state:
            st.session_state.current_emails.append(draft_info)
        return (
            "ইমেল পাঠানোর জন্য Streamlit Secrets-এ `GMAIL_USER` এবং "
            "`GMAIL_APP_PASSWORD` সেট করা নেই। খসড়াটি স্ক্রিনে রাখা হয়েছে।"
        )

    try:
        msg = EmailMessage()
        msg["Subject"] = subject.strip()
        msg["From"] = gmail_user
        msg["To"] = recipient_email.strip()
        msg.set_content(body.strip())

        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=15) as smtp:
            smtp.login(gmail_user, gmail_pass)
            smtp.send_message(msg)

        draft_info["sent"] = True
        log_tool(
            f"📤 ইমেল প্রেরণ টুল: '{recipient_email}'-এ ইমেল পাঠানো হয়েছে"
        )
        if "current_emails" in st.session_state:
            st.session_state.current_emails.append(draft_info)
        return f"'{recipient_email}' ঠিকানায় ইমেলটি সফলভাবে পাঠানো হয়েছে।"
    except Exception as e:
        if "current_emails" in st.session_state:
            st.session_state.current_emails.append(draft_info)
        return f"ইমেল পাঠাতে ত্রুটি হয়েছে: {str(e)}"


def build_website(
    html_code: str,
    filename: str = "website.html",
    title: str = "StudyRoom Web Page",
) -> str:
    """সম্পূর্ণ HTML5, CSS ও JavaScript দিয়ে একটি রেসপনসিভ ওয়েবসাইট
    তৈরি করে, চ্যাট বক্সে লাইভ প্রিভিউ দেখায় এবং .html ফাইল সেভ করে।
    """
    clean_name = re.sub(r"[^\w\-_\.]", "_", filename).strip()
    if not clean_name.endswith(".html"):
        clean_name += ".html"

    with open(clean_name, "w", encoding="utf-8") as f:
        f.write(html_code)

    site_data = {
        "filename": clean_name,
        "title": title,
        "html": html_code,
    }
    log_tool(
        f"🌐 ওয়েবসাইট নির্মাতা টুল: '{clean_name}' তৈরি ও লাইভ করা হয়েছে"
    )
    if "current_websites" in st.session_state:
        st.session_state.current_websites.append(site_data)
    st.session_state["latest_website"] = site_data
    return (
        f"'{title}' ({clean_name}) ওয়েবসাইটটি তৈরি হয়েছে এবং "
        "স্ক্রিনে লাইভ প্রিভিউ ও ডাউনলোড বাটন যুক্ত করা হয়েছে।"
    )


def save_study_note(topic: str, content: str) -> str:
    """নতুন কোনো বিষয় বা টপিকের নোট স্থায়ীভাবে ফাইলে সংরক্ষণ করে।"""
    log_tool(f"💾 সংরক্ষণ টুল: '{topic}' বিষয়ের নোট সেভ করা হয়েছে")
    notes = load_notes()
    notes[topic] = content
    with open(NOTES_FILE, "w", encoding="utf-8") as f:
        json.dump(notes, f, ensure_ascii=False, indent=2)
    return f"'{topic}' বিষয়ের নোটটি সফলভাবে সংরক্ষণ করা হয়েছে।"


def search_study_notes(topic: str) -> str:
    """নির্দিষ্ট কোনো বিষয় বা টপিকের ওপর সংরক্ষিত নোট খুঁজে বের করে।"""
    log_tool(f"🔍 নোট অনুসন্ধান টুল: '{topic}' বিষয়ে নোট খোঁজা হয়েছে")
    notes = load_notes()
    for key, value in notes.items():
        if topic.lower() in key.lower() or key.lower() in topic.lower():
            return f"{key}: {value}"
    return f"'{topic}' বিষয়ে কোনো সংরক্ষিত নোট পাওয়া যায়নি।"


def calculate_mcq_score(correct: int, wrong: int) -> float:
    """সঠিক ও ভুল উত্তর থেকে নেগেটিভ মার্কিংসহ মোট নম্বর হিসাব করে।"""
    log_tool(f"🧮 ক্যালকুলেটর টুল: সঠিক {correct}, ভুল {wrong}-এর নম্বর হিসাব")
    return (correct * 1.0) - (wrong * 0.50)


def read_uploaded_document() -> str:
    """আপলোড করা PDF বা Word ডকুমেন্টের ভেতরের লেখা পড়ে আনে।"""
    doc_name = st.session_state.get("uploaded_doc_name", "")
    doc_text = st.session_state.get("uploaded_doc_text", "")
    if not doc_name:
        return (
            "বর্তমানে কোনো PDF বা Word ফাইল আপলোড করা নেই। "
            "ব্যবহারকারীকে নিচের '+' বাটনে ক্লিক করে ফাইল যুক্ত করতে বলো।"
        )
    if not doc_text:
        return (
            f"'{doc_name}' ফাইলটি আপলোড করা হয়েছে, "
            "কিন্তু এর ভেতর থেকে পাঠযোগ্য লেখা উদ্ধার করা যায়নি।"
        )
    log_tool(f"📄 ডকুমেন্ট রিডার টুল: '{doc_name}' ফাইলটি পড়া হয়েছে")
    return f"ফাইলের নাম: {doc_name}\n\nবিষয়বস্তু:\n{doc_text}"


def generate_diagram(
    matplotlib_code: str, filename: str = "diagram.png"
) -> str:
    """Python matplotlib কোড চালিয়ে জ্যামিতিক চিত্র বা গ্রাফ তৈরি করে।"""
    clean_name = re.sub(r"[^\w\-_\.]", "_", filename).strip()
    if not clean_name.endswith(".png"):
        clean_name += ".png"

    plt.close("all")
    fig, ax = plt.subplots(figsize=(6, 4), dpi=150)
    safe_globals = {
        "plt": plt,
        "math": math,
        "__builtins__": __builtins__,
    }
    safe_locals = {"fig": fig, "ax": ax}

    try:
        exec(matplotlib_code, safe_globals, safe_locals)
        plt.tight_layout()
        plt.savefig(clean_name, bbox_inches="tight", dpi=150)
        plt.close("all")

        log_tool(f"🎨 চিত্র অঙ্কন টুল: '{clean_name}' ডায়াগ্রাম আঁকা হয়েছে")
        if "current_images" in st.session_state:
            st.session_state.current_images.append(clean_name)
        st.session_state["latest_image"] = clean_name
        return (
            f"'{clean_name}' চিত্রটি সফলভাবে আঁকা হয়েছে "
            "এবং ব্যবহারকারীর স্ক্রিনে প্রদর্শিত হচ্ছে।"
        )
    except Exception as e:
        plt.close("all")
        return (
            f"চিত্র আঁকার কোডে ত্রুটি হয়েছে: {str(e)}। "
            "কোডটি সংশোধন করে আবার generate_diagram টুল চালাও।"
        )


def export_to_word(filename: str, title: str, content: str) -> str:
    """নোট, সারসংক্ষেপ বা প্রশ্নোত্তর Word (.docx) ফাইলে সংরক্ষণ করে।"""
    clean_name = re.sub(r"[^\w\-_\. ]", "_", filename).strip()
    if not clean_name.endswith(".docx"):
        clean_name += ".docx"
    log_tool(f"📝 Word এক্সপোর্ট টুল: '{clean_name}' তৈরি করা হয়েছে")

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
    return (
        f"'{clean_name}' নামে Word ফাইলটি তৈরি হয়েছে। "
        "চ্যাট উত্তরের নিচে এবং সাইডবারে ডাউনলোড বাটন যুক্ত করা হয়েছে।"
    )


def search_academic_articles(
    query: str, years_back: int = 10, limit: int = 8
) -> str:
    """OpenAlex একাডেমিক ডেটাবেস থেকে পিয়ার-রিভিউড গবেষণা প্রবন্ধ,
    লেখক, প্রকাশের সাল ও সরাসরি DOI লিংক খুঁজে আনে।
    """
    current_year = datetime.now().year
    start_year = current_year - max(1, years_back)
    safe_limit = min(max(1, limit), 15)
    log_tool(
        f"🎓 একাডেমিক আর্টিকেল সার্চ টুল: '{query}' "
        f"({start_year}-{current_year}) খোঁজা হয়েছে"
    )

    encoded_q = urllib.parse.quote(query)
    api_url = (
        f"https://api.openalex.org/works?search={encoded_q}"
        f"&filter=from_publication_date:{start_year}-01-01"
        f"&sort=cited_by_count:desc&per-page={safe_limit}"
    )

    req = urllib.request.Request(
        api_url,
        headers={
            "User-Agent": "StudyRoomAgent/1.0 (mailto:research@studyroom.com.bd)"
        },
    )

    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        results = data.get("results", [])
        if not results:
            return (
                f"'{query}' বিষয়ে {start_year}-{current_year} সালের মধ্যে "
                "কোনো আর্টিকেল পাওয়া যায়নি।"
            )

        lines = [
            f"'{query}' বিষয়ে {start_year}-{current_year} সালের "
            f"শীর্ষ {len(results)}টি গবেষণা প্রবন্ধ:\n"
        ]
        for idx, item in enumerate(results, 1):
            title = item.get("title") or "শিরোনামহীন প্রবন্ধ"
            year = item.get("publication_year") or "N/A"
            citations = item.get("cited_by_count", 0)

            authorships = item.get("authorships") or []
            authors = [
                a.get("author", {}).get("display_name", "")
                for a in authorships[:3]
                if a.get("author", {}).get("display_name")
            ]
            author_str = ", ".join(authors) if authors else "অজানা লেখক"
            if len(authorships) > 3:
                author_str += " et al."

            primary_loc = item.get("primary_location") or {}
            source_info = primary_loc.get("source") or {}
            journal = source_info.get("display_name") or "Academic Journal"

            article_url = (
                item.get("doi")
                or primary_loc.get("landing_page_url")
                or primary_loc.get("pdf_url")
                or item.get("id")
            )

            lines.append(
                f"{idx}. **{title}** ({year})\n"
                f"   - লেখক: {author_str}\n"
                f"   - জার্নাল: {journal} | সাইটেশন: {citations}\n"
                f"   - লিংক: {article_url}"
            )
        return "\n\n".join(lines)
    except Exception as e:
        return f"একাডেমিক ডেটাবেস অনুসন্ধানে সাময়িক ত্রুটি হয়েছে: {str(e)}"


def search_live_web(query: str) -> str:
    """সাম্প্রতিক খবর বা সাধারণ তথ্যের জন্য ইন্টারনেটে লাইভ সার্চ করে।"""
    log_tool(f"🌐 লাইভ ওয়েব সার্চ টুল: '{query}' বিষয়ে অনুসন্ধান করা হয়েছে")
    client = st.session_state.client
    for attempt in range(1, 3):
        try:
            res = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=f"নিচের বিষয়ে নির্ভরযোগ্য ও সাম্প্রতিক তথ্য দাও: {query}",
                config=types.GenerateContentConfig(
                    tools=[types.Tool(google_search=types.GoogleSearch())],
                    temperature=0.2,
                ),
            )
            output = res.text or "কোনো তথ্য পাওয়া যায়নি।"
            sources = []
            if res.candidates and getattr(
                res.candidates[0], "grounding_metadata", None
            ):
                chunks = (
                    getattr(
                        res.candidates[0].grounding_metadata,
                        "grounding_chunks",
                        None,
                    )
                    or []
                )
                for ch in chunks[:3]:
                    web_info = getattr(ch, "web", None)
                    if web_info and getattr(web_info, "uri", None):
                        title = getattr(web_info, "title", "সূত্র")
                        sources.append(f"- [{title}]({web_info.uri})")
            if sources:
                output += "\n\n**তথ্যসূত্র:**\n" + "\n".join(sources)
            return output
        except errors.ClientError as e:
            if "429" in str(e) or "RESOURCE_EXHAUSTED" in str(e):
                return (
                    "Google Search Grounding-এর ফ্রি টিয়ার কোটা সীমা পূর্ণ হয়েছে। "
                    "গবেষণা প্রবন্ধ খুঁজতে 'search_academic_articles' টুল ব্যবহার করো।"
                )
            return f"সার্চ অনুরোধে ত্রুটি: {str(e)}"
        except errors.ServerError:
            if attempt < 2:
                time.sleep(2)
            else:
                return "ওয়েব সার্চ সার্ভার সাময়িকভাবে ব্যস্ত আছে।"


agent_instruction = """
তুমি একজন বুদ্ধিমান ব্যক্তিগত সহকারী এজেন্ট (StudyRoom Agent)।
ব্যবহারকারী লিখে বা সরাসরি মাইক্রোফোনে কথা বলে নির্দেশ দিতে পারেন।
গুরুত্বপূর্ণ নিয়ম:
- ব্যবহারকারী যা বলবেন বা লিখবেন, সরাসরি সে অনুযায়ী কাজ করবে ও উত্তর দেবে। ব্যবহারকারী কী বলেছেন তা আলাদা করে পুনরাবৃত্তি করবে না।
- ব্যবহারকারী যদি স্পষ্টভাবে বলেন "যা লেখা হয়েছে তা পড়", "পড়ে শোনাও" বা কোনো লেখা পড়ে শোনাতে বলেন, কেবল তখনই 'read_aloud' টুল ব্যবহার করবে। অন্যথায় অডিও পড়ার টুল চালাবে না।

তোমার ১২টি টুল রয়েছে:
1. 'play_youtube_song': ব্যবহারকারী ইউটিউব থেকে কোনো গান, গজল, সুর বা ভিডিও চালাতে বা শোনাতে বললে ইউটিউব থেকে গানটি খুঁজে প্লেয়ারে চালিয়ে দিতে।
2. 'read_aloud': ব্যবহারকারী যখন "যা লেখা হয়েছে তা পড়" বা কোনো লেখা পড়ে শোনাতে বলেন তখন অডিওতে পড়ে শোনাতে (আগের লেখা পড়তে text_to_read ফাঁকা রাখবে)।
3. 'draft_and_send_email': ইমেল লিখতে (confirm_send=False) এবং অনুমতি পেলে পাঠাতে (confirm_send=True)।
4. 'build_website': সম্পূর্ণ রেসপনসিভ একক HTML5 ওয়েবসাইট তৈরি করে লাইভ প্রিভিউ দেখাতে।
5. 'search_academic_articles': পিয়ার-রিভিউড গবেষণা প্রবন্ধ ও DOI লিংক খুঁজতে।
6. 'read_uploaded_document': আপলোড করা PDF বা Word ফাইল পড়তে।
7. 'generate_diagram': জ্যামিতিক চিত্র বা লেখচিত্র আঁকতে (লেবেল ইংরেজিতে দেবে)।
8. 'save_study_note': কোনো তথ্য স্থায়ী মেমোরিতে সেভ করতে।
9. 'search_study_notes': নিজের সংরক্ষিত নোট খুঁজতে।
10. 'export_to_word': তৈরি করা নোট বা সমাধান Word (.docx) ফাইলে রূপান্তর করতে।
11. 'search_live_web': সাম্প্রতিক সাধারণ তথ্যের জন্য ইন্টারনেটে সার্চ করতে।
12. 'calculate_mcq_score': নেগেটিভ মার্কিংসহ MCQ পরীক্ষার নম্বর হিসাব করতে।

গাণিতিক প্রতীক লেখার সময় '$...$' (যেমন $\\triangle ABC$) ব্যবহার করবে।
"""

# API Key যাচাই ও ক্লায়েন্ট সেটআপ
api_key = get_secret("GEMINI_API_KEY")
if not api_key:
    st.error(
        "⚠️ GEMINI_API_KEY পাওয়া যায়নি! "
        "Streamlit Cloud-এর Settings → Secrets-এ `GEMINI_API_KEY` যুক্ত করুন।"
    )
    st.stop()

if "client" not in st.session_state:
    st.session_state.client = genai.Client(api_key=api_key)

if "chat" not in st.session_state:
    st.session_state.chat = st.session_state.client.chats.create(
        model="gemini-3.5-flash-lite",
        config=types.GenerateContentConfig(
            system_instruction=agent_instruction,
            tools=[
                play_youtube_song,
                read_aloud,
                draft_and_send_email,
                build_website,
                search_academic_articles,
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


def render_email_cards(email_list: list):
    for em in email_list:
        status = (
            "✅ পাঠানো হয়েছে (Sent)"
            if em.get("sent")
            else "📝 ইমেল খসড়া (Draft — পাঠানোর অপেক্ষায়)"
        )
        with st.container(border=True):
            st.caption(status)
            st.markdown(f"**প্রাপক (To):** `{em.get('to', '')}`")
            st.markdown(f"**বিষয় (Subject):** {em.get('subject', '')}")
            st.divider()
            st.text(em.get("body", ""))


def render_website_previews(site_list: list, key_prefix: str):
    for idx, site in enumerate(site_list):
        with st.container(border=True):
            st.subheader(f"🌐 {site.get('title', 'Web Preview')}")
            components.html(site.get("html", ""), height=500, scrolling=True)
            st.download_button(
                label=f"📥 ওয়েবসাইট ডাউনলোড করুন ({site.get('filename', 'site.html')})",
                data=site.get("html", "").encode("utf-8"),
                file_name=site.get("filename", "website.html"),
                mime="text/html",
                key=f"{key_prefix}_web_{idx}_{site.get('filename')}",
            )


def handle_direct_read_aloud(display_user_text: str):
    """'যা লেখা হয়েছে তা পড়' বললে সরাসরি আগের লেখাটি পড়ে শোনায়।"""
    last_text = get_last_assistant_text()
    st.session_state.messages.append(
        {"role": "user", "content": display_user_text}
    )
    with st.chat_message("user"):
        st.markdown(display_user_text)

    with st.chat_message("assistant"):
        if not last_text:
            msg = "পড়ে শোনানোর মতো কোনো লেখা এখনো স্ক্রিনে নেই।"
            st.markdown(msg)
            st.session_state.messages.append(
                {"role": "assistant", "content": msg}
            )
            return

        st.info("🔊 ভয়েস রিডার টুল: লেখাটি পড়ে শোনানো হচ্ছে")
        voice = st.session_state.get(
            "selected_voice", "bn-BD-NabanitaNeural"
        )
        tts_bytes = generate_voice_reply(last_text, voice)
        reply = "সর্বশেষ লেখাটি পড়ে শোনানো হচ্ছে।"
        st.markdown(reply)
        if tts_bytes:
            render_audio_player(tts_bytes, autoplay=True)

        st.session_state.messages.append(
            {
                "role": "assistant",
                "content": reply,
                "tools": ["🔊 ভয়েস রিডার টুল: লেখাটি পড়ে শোনানো হচ্ছে"],
                "tts_bytes": tts_bytes,
            }
        )


def run_agent_turn(payload, display_user_text: str):
    """টেক্সট বা ভয়েস উভয় ইনপুট প্রক্রিয়াকরণের সাধারণ ফাংশন।"""
    st.session_state.messages.append(
        {"role": "user", "content": display_user_text}
    )
    with st.chat_message("user"):
        st.markdown(display_user_text)

    with st.chat_message("assistant"):
        st.session_state.current_tools = []
        st.session_state.current_images = []
        st.session_state.current_docx = []
        st.session_state.current_emails = []
        st.session_state.current_websites = []
        st.session_state.current_videos = []
        st.session_state.current_tts_bytes = None

        with st.spinner("কাজ চলছে..."):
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
                        reply = (
                            "⚠️ সার্ভার সাময়িকভাবে ব্যস্ত আছে। "
                            "কয়েক সেকেন্ড পর আবার চেষ্টা করুন।"
                        )

        used_tools = list(st.session_state.current_tools)
        drawn_images = list(st.session_state.current_images)
        created_docx = list(st.session_state.current_docx)
        created_emails = list(st.session_state.current_emails)
        created_websites = list(st.session_state.current_websites)
        played_videos = list(st.session_state.current_videos)
        tts_bytes = st.session_state.get("current_tts_bytes")

        for t in used_tools:
            st.info(t)
        if played_videos:
            render_video_players(played_videos, autoplay=True)
        if created_emails:
            render_email_cards(created_emails)
        if created_websites:
            render_website_previews(
                created_websites, f"live_{len(st.session_state.messages)}"
            )
        for img_path in drawn_images:
            if os.path.exists(img_path):
                st.image(img_path, width=480)

        st.markdown(reply)

        if tts_bytes and not played_videos:
            render_audio_player(tts_bytes, autoplay=True)

        for d_idx, doc_path in enumerate(created_docx):
            if os.path.exists(doc_path):
                with open(doc_path, "rb") as f:
                    st.download_button(
                        label=f"📥 Word ফাইল ডাউনলোড করুন ({doc_path})",
                        data=f.read(),
                        file_name=doc_path,
                        mime=(
                            "application/vnd.openxmlformats-officedocument"
                            ".wordprocessingml.document"
                        ),
                        key=(
                            f"live_dl_{len(st.session_state.messages)}"
                            f"_{d_idx}_{doc_path}"
                        ),
                    )

        st.session_state.messages.append(
            {
                "role": "assistant",
                "content": reply,
                "tools": used_tools,
                "images": drawn_images,
                "docx_files": created_docx,
                "emails": created_emails,
                "websites": created_websites,
                "videos": played_videos,
                "tts_bytes": tts_bytes,
            }
        )

        if any(
            "সংরক্ষণ টুল" in t or "Word এক্সপোর্ট টুল" in t
            for t in used_tools
        ):
            st.rerun()


# --- বাম পাশের সাইডবার ---
with st.sidebar:
    st.header("🔊 ভয়েস রিডার সেটিংস")
    voice_choice = st.selectbox(
        "পড়ে শোনানোর কণ্ঠস্বর",
        options=["bn-BD-NabanitaNeural", "bn-BD-PradeepNeural"],
        format_func=lambda v: (
            "নারী কণ্ঠ (নবনিতা)" if "Nabanita" in v else "পুরুষ কণ্ঠ (প্রদীপ)"
        ),
    )
    st.session_state["selected_voice"] = voice_choice
    st.caption("টিপস: 'যা লেখা হয়েছে তা পড়' বললেই কেবল পড়ে শোনাবে।")

    st.divider()
    if st.session_state.get("uploaded_doc_name"):
        st.header("📎 সক্রিয় ডকুমেন্ট")
        doc_n = st.session_state["uploaded_doc_name"]
        doc_c = len(st.session_state.get("uploaded_doc_text", ""))
        doc_m = st.session_state.get("uploaded_doc_mode", "")
        st.success(f"{doc_n} ({doc_c} অক্ষর • {doc_m})")
        st.divider()

    st.header("🧠 এজেন্টের স্থায়ী মেমোরি")
    saved_notes = load_notes()
    for k, v in saved_notes.items():
        with st.expander(f"📌 {k}"):
            st.write(v)

    latest_docx = st.session_state.get("latest_docx")
    if latest_docx