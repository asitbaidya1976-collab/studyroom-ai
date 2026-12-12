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

st.set_page_config(page_title="StudyRoom Agentic AI", page_icon="🤖", layout="wide")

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
            "সংবিধান": "বাংলাদেশের সংবিধান ১৯৭২ সালের ৪ নভেম্বর গণপরিষদে গৃহীত হয় এবং ১৬ ডিসেম্বর কার্যকর হয়।",
            "চাহিদা বিধি": "অন্যান্য অবস্থা অপরিবর্তিত থাকলে কোনো দ্রব্যের দাম বাড়লে চাহিদা কমে এবং দাম কমলে চাহিদা বাড়ে।",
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
    search_term = query if ("song" in q_lower or "music" in q_lower or "গান" in query) else f"{query} song"
    encoded_q = urllib.parse.quote(search_term)
    search_url = f"https://www.youtube.com/results?search_query={encoded_q}"

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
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
                for item in section.get("itemSectionRenderer", {}).get("contents", []):
                    vr = item.get("videoRenderer")
                    if vr and vr.get("videoId"):
                        vid = vr["videoId"]
                        runs = vr.get("title", {}).get("runs", [])
                        vtitle = runs[0].get("text", query) if runs else query
                        return vid, vtitle

        id_match = re.search(r'"videoId":"([a-zA-Z0-9_-]{11})"', html)
        if id_match:
            return id_match.group(1), query
    except Exception:
        pass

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
        url_match = re.search(r"(?:youtube\.com/watch\?v=|youtu\.be/)([a-zA-Z0-9_-]{11})", res.text or "")
        if url_match:
            return url_match.group(1), query
    except Exception:
        pass

    return None, query


def render_video_players(video_list: list, autoplay: bool = False):
    video_params = inspect.signature(st.video).parameters
    kwargs = {"autoplay": True} if (autoplay and "autoplay" in video_params) else {}
    for vid_item in video_list:
        url = vid_item.get("url", "")
        title = vid_item.get("title", "YouTube Song")
        if url:
            st.caption(f"🎶 **{title}** — [YouTube-এ সরাসরি খুলুন]({url})")
            st.video(url, **kwargs)


def clean_text_for_speech(raw_text: str) -> str:
    text = re.sub(r"```[\s\S]*?```", " কোড স্ক্রিনে দেওয়া হয়েছে। ", raw_text)
    text = re.sub(r"\[([^\]]+)\]\([^\)]+\)", r"\1", text)
    text = re.sub(r"https?://\S+", "", text)
    text = re.sub(r"[*#`$>_~]", " ", text)
    return re.sub(r"\s+", " ", text).strip()[:1500]


async def _synthesize_edge_tts(text: str, voice: str, out_path: str):
    communicate = edge_tts.Communicate(text, voice)
    await communicate.save(out_path)


def generate_voice_reply(text: str, voice: str) -> bytes | None:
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
                pool.submit(asyncio.run, _synthesize_edge_tts(clean_txt, voice, tmp_mp3)).result(timeout=20)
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
    for m in reversed(st.session_state.get("messages", [])):
        if m.get("role") == "assistant" and m.get("content"):
            return m["content"]
    return ""


def is_read_aloud_command(text: str) -> bool:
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

        ocr_prompt = "এই স্ক্যান করা PDF ডকুমেন্টের সব লেখা, শিরোনাম, সংখ্যা ও টেবিলের তথ্য নির্ভুলভাবে টেক্সট আকারে বের করে দাও।"
        for attempt in range(1, 4):
            try:
                g_file = client.files.upload(file=io.BytesIO(file_bytes), config={"mime_type": "application/pdf"})
                res = client.models.generate_content(model="gemini-3.5-flash-lite", contents=[g_file, ocr_prompt])
                return (res.text or "").strip()[:30000], "স্ক্যানড PDF (Vision OCR)"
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


# --- এজেন্টের ১২টি কাস্টম টুল ---

def play_youtube_song(song_query: str) -> str:
    """ইউটিউব থেকে যেকোনো গান, গজল বা সুর খুঁজে চ্যাট স্ক্রিনে চালিয়ে দেয়।"""
    vid, vtitle = _find_youtube_video(song_query)
    if not vid:
        return f"দুঃখিত, '{song_query}' গানটি ইউটিউবে খুঁজে পাওয়া যায়নি।"
    yt_url = f"