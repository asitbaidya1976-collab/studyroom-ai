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
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
try:
    import edge_tts
except ImportError:
    edge_tts = None
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import streamlit as st
import streamlit.components.v1 as components
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from dotenv import load_dotenv
from pypdf import PdfReader, PdfWriter
from google import genai
from google.genai import types, errors

st.set_page_config(
    page_title="StudyRoom Agentic AI",
    page_icon="🤖",
    layout="wide",
)

# --- StudyRoom.com.bd কালার থিম (ম্যাজেন্টা-পার্পল ও সফট ল্যাভেন্ডার) ও চ্যাট CSS ---
st.markdown(
    """
    <style>
    /* মূল ব্যাকগ্রাউন্ড ও ফন্ট */
    .stApp {
        background-color: #FCFAFE !important;
        color: #1E1B24 !important;
    }
    [data-testid="stMainBlockContainer"] {
        max-width: 780px !important;
        margin-left: auto !important;
        margin-right: auto !important;
        padding-top: 1.8rem !important;
    }
    [data-testid="stBottomBlockContainer"] {
        max-width: 720px !important;
        margin-left: auto !important;
        margin-right: auto !important;
        padding-left: 1rem !important;
        padding-right: 1rem !important;
        background-color: transparent !important;
    }
    [data-testid="stChatInput"] {
        max-width: 680px !important;
        margin-left: auto !important;
        margin-right: auto !important;
    }
    [data-testid="stChatInput"] > div {
        border-radius: 28px !important;
        border: 1.5px solid #E2D4EE !important;
        background-color: #FFFFFF !important;
        box-shadow: 0 2px 12px rgba(158, 34, 150, 0.08) !important;
        padding-left: 6px !important;
        padding-right: 6px !important;
    }
    [data-testid="stChatInput"] textarea {
        color: #111827 !important;
        -webkit-text-fill-color: #111827 !important;
    }
    [data-testid="stChatInput"] > div:focus-within {
        border-color: #9E2296 !important;
        box-shadow: 0 2px 14px rgba(158, 34, 150, 0.16) !important;
    }

    /* সাইডবার: studyroom.com.bd ড্যাশবোর্ডের সাথে মিল রেখে সাদা ও সফট ল্যাভেন্ডার থিম */
    [data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #EAE2F2 !important;
        color: #1E1B24 !important;
    }
    [data-testid="stSidebar"] > div:first-child {
        background-color: #FFFFFF !important;
        padding-top: 1.1rem !important;
    }

    /* সাইডবারের সব সেকশন শিরোনাম ছোট ও পরিপাটি করা */
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3,
    .sr-sb-title {
        font-size: 0.85rem !important;
        font-weight: 700 !important;
        color: #3B1740 !important;
        margin: 2px 0 6px 0 !important;
        padding: 4px 8px !important;
        background-color: #F6EBFD !important;
        border-radius: 7px !important;
        letter-spacing: 0.1px !important;
    }

    /* ১-ক্লিক বোর্ড প্রশ্নপত্র এক্সপ্যান্ডার শিরোনাম বোল্ড ও ব্র্যান্ড পার্পল করা */
    [data-testid="stSidebar"] [data-testid="stExpander"] {
        border: 1px solid #E5D4F0 !important;
        border-radius: 10px !important;
        background-color: #FCF9FE !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] summary {
        background-color: #F6EBFD !important;
        border-radius: 9px !important;
        padding: 6px 10px !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] summary p,
    [data-testid="stSidebar"] [data-testid="stExpander"] summary strong {
        font-size: 0.88rem !important;
        font-weight: 800 !important;
        color: #9E2296 !important;
    }

    /* সাইডবার ইনপুট বক্স: ব্যবহারকারীর লেখা যেন গাঢ় ও স্পষ্ট কালো দেখায় (Dark Mode-এও অস্পষ্ট হবে না) */
    [data-testid="stSidebar"] input,
    [data-testid="stSidebar"] textarea {
        background-color: #FFFFFF !important;
        color: #111827 !important;
        -webkit-text-fill-color: #111827 !important;
        caret-color: #9E2296 !important;
        border: 1.5px solid #CBB6DF !important;
        border-radius: 7px !important;
        font-size: 0.85rem !important;
        font-weight: 600 !important;
        opacity: 1 !important;
    }
    [data-testid="stSidebar"] input:focus,
    [data-testid="stSidebar"] textarea:focus {
        border-color: #9E2296 !important;
        box-shadow: 0 0 0 2px rgba(158, 34, 150, 0.15) !important;
    }
    [data-testid="stSidebar"] input::placeholder,
    [data-testid="stSidebar"] textarea::placeholder {
        color: #6B7280 !important;
        -webkit-text-fill-color: #6B7280 !important;
        font-weight: 400 !important;
        opacity: 1 !important;
    }

    /* সিলেক্ট বক্স, রেডিও বাটন ও লেবেল স্পষ্ট করা */
    [data-testid="stSidebar"] [data-baseweb="select"] > div {
        background-color: #FFFFFF !important;
        border: 1.5px solid #CBB6DF !important;
        border-radius: 7px !important;
        font-size: 0.84rem !important;
    }
    [data-testid="stSidebar"] [data-baseweb="select"] span,
    [data-testid="stSidebar"] [data-baseweb="select"] div {
        color: #111827 !important;
        -webkit-text-fill-color: #111827 !important;
        font-weight: 600 !important;
    }
    [data-testid="stSidebar"] label p,
    [data-testid="stSidebar"] [data-testid="stRadio"] p,
    [data-testid="stSidebar"] [data-testid="stMarkdownContainer"] p {
        color: #1F2937 !important;
    }
    [data-testid="stSidebar"] label p {
        font-size: 0.80rem !important;
        font-weight: 600 !important;
    }
    [data-testid="stSidebar"] [data-testid="stNumberInput"] button {
        background-color: #F6EBFD !important;
        color: #3B1740 !important;
        border-color: #CBB6DF !important;
    }

    /* প্রাইমারি ও সেকেন্ডারি বাটন (StudyRoom ম্যাজেন্টা-পার্পল) */
    button[kind="primary"],
    [data-testid="stFormSubmitButton"] button {
        background-color: #9E2296 !important;
        border-color: #9E2296 !important;
        color: #FFFFFF !important;
        -webkit-text-fill-color: #FFFFFF !important;
        font-weight: 600 !important;
        border-radius: 8px !important;
    }
    button[kind="primary"]:hover,
    [data-testid="stFormSubmitButton"] button:hover {
        background-color: #821A7B !important;
        border-color: #821A7B !important;
    }
    [data-testid="stSidebar"] button[kind="secondary"] {
        background-color: #F6EBFD !important;
        color: #9E2296 !important;
        -webkit-text-fill-color: #9E2296 !important;
        border: 1px solid #E3C9F0 !important;
        font-weight: 600 !important;
        font-size: 0.82rem !important;
        border-radius: 8px !important;
    }
    [data-testid="stSidebar"] button[kind="secondary"]:hover {
        background-color: #EDD8F9 !important;
        border-color: #9E2296 !important;
    }
    [data-testid="stSidebar"] hr {
        margin: 0.65rem 0 !important;
        border-color: #ECE4F4 !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

NOTES_FILE = "study_notes.json"
CONTACTS_FILE = "whatsapp_contacts.json"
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


def normalize_bd_phone(raw_phone: str) -> str:
    """ফোন নম্বরকে আন্তর্জাতিক WhatsApp ফরম্যাটে (যেমন 88017...) রূপান্তর করে।"""
    digits = re.sub(r"\D", "", raw_phone or "")
    if digits.startswith("01") and len(digits) == 11:
        digits = "88" + digits
    return digits


def load_contacts() -> dict:
    if not os.path.exists(CONTACTS_FILE):
        with open(CONTACTS_FILE, "w", encoding="utf-8") as f:
            json.dump({}, f, ensure_ascii=False, indent=2)
        return {}
    try:
        with open(CONTACTS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def log_tool(msg: str):
    if "current_tools" in st.session_state:
        st.session_state.current_tools.append(msg)


# --- বাংলা ও ইংরেজি অধ্যায় নম্বর শনাক্তকরণ এবং সূচিপত্র তৈরি ---

ORDINAL_TO_NUM = {
    "প্রথম": 1, "১ম": 1, "এক": 1, "১": 1, "first": 1, "1st": 1, "1": 1, "i": 1,
    "দ্বিতীয়": 2, "দ্বিতীয়": 2, "২য়": 2, "২য়": 2, "দুই": 2, "২": 2, "second": 2, "2nd": 2, "2": 2, "ii": 2,
    "তৃতীয়": 3, "তৃতীয়": 3, "৩য়": 3, "৩য়": 3, "তিন": 3, "৩": 3, "third": 3, "3rd": 3, "3": 3, "iii": 3,
    "চতুর্থ": 4, "৪র্থ": 4, "চার": 4, "৪": 4, "fourth": 4, "4th": 4, "4": 4, "iv": 4,
    "পঞ্চম": 5, "৫ম": 5, "পাঁচ": 5, "৫": 5, "fifth": 5, "5th": 5, "5": 5, "v": 5,
    "ষষ্ঠ": 6, "৬ষ্ঠ": 6, "ছয়": 6, "ছয়": 6, "৬": 6, "sixth": 6, "6th": 6, "6": 6, "vi": 6,
    "সপ্তম": 7, "৭ম": 7, "সাত": 7, "৭": 7, "seventh": 7, "7th": 7, "7": 7, "vii": 7,
    "অষ্টম": 8, "৮ম": 8, "আট": 8, "৮": 8, "eighth": 8, "8th": 8, "8": 8, "viii": 8,
    "নবম": 9, "৯ম": 9, "নয়": 9, "নয়": 9, "৯": 9, "ninth": 9, "9th": 9, "9": 9, "ix": 9,
    "দশম": 10, "১০ম": 10, "দশ": 10, "১০": 10, "tenth": 10, "10th": 10, "10": 10, "x": 10,
    "একাদশ": 11, "১১শ": 11, "১১তম": 11, "১১": 11, "eleventh": 11, "11th": 11, "11": 11, "xi": 11,
    "দ্বাদশ": 12, "১২শ": 12, "১২তম": 12, "১২": 12, "twelfth": 12, "12th": 12, "12": 12, "xii": 12,
    "ত্রয়োদশ": 13, "ত্রয়োদশ": 13, "১৩শ": 13, "১৩তম": 13, "১৩": 13, "thirteenth": 13, "13th": 13, "13": 13,
    "চতুর্দশ": 14, "১৪শ": 14, "১৪তম": 14, "১৪": 14, "fourteenth": 14, "14th": 14, "14": 14,
    "পঞ্চদশ": 15, "১৫শ": 15, "১৫তম": 15, "১৫": 15, "fifteenth": 15, "15th": 15, "15": 15,
    "ষোড়শ": 16, "ষোড়শ": 16, "১৬শ": 16, "১৬তম": 16, "১৬": 16, "16th": 16, "16": 16,
    "সপ্তদশ": 17, "১৭শ": 17, "১৭তম": 17, "১৭": 17, "17th": 17, "17": 17,
    "অষ্টাদশ": 18, "১৮শ": 18, "১৮তম": 18, "১৮": 18, "18th": 18, "18": 18,
    "ঊনবিংশ": 19, "১৯শ": 19, "১৯তম": 19, "১৯": 19, "19th": 19, "19": 19,
    "বিংশ": 20, "২০শ": 20, "২০তম": 20, "২০": 20, "20th": 20, "20": 20,
}

BN_ORDINAL_NAMES = {
    1: "প্রথম অধ্যায়",
    2: "দ্বিতীয় অধ্যায়",
    3: "তৃতীয় অধ্যায়",
    4: "চতুর্থ অধ্যায়",
    5: "পঞ্চম অধ্যায়",
    6: "ষষ্ঠ অধ্যায়",
    7: "সপ্তম অধ্যায়",
    8: "অষ্টম অধ্যায়",
    9: "নবম অধ্যায়",
    10: "দশম অধ্যায়",
    11: "একাদশ অধ্যায়",
    12: "দ্বাদশ অধ্যায়",
    13: "ত্রয়োদশ অধ্যায়",
    14: "চতুর্দশ অধ্যায়",
    15: "পঞ্চদশ অধ্যায়",
    16: "ষোড়শ অধ্যায়",
    17: "সপ্তদশ অধ্যায়",
    18: "অষ্টাদশ অধ্যায়",
    19: "ঊনবিংশ অধ্যায়",
    20: "বিংশ অধ্যায়",
}

_BN_DIGITS_MAP = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")
_EN_TO_BN_DIGITS = str.maketrans("0123456789", "০১২৩৪৫৬৭৮৯")


def to_bn_num(val) -> str:
    return str(val).translate(_EN_TO_BN_DIGITS)


def _parse_chapter_number(text: str) -> int | None:
    """'প্রথম অধ্যায়', '২য় অধ্যায়', 'অধ্যায়-৩', 'Chapter 4' থেকে অধ্যায় সংখ্যা বের করে।"""
    norm = unicodedata.normalize("NFC", (text or "").strip()).lower()
    if not norm:
        return None

    clean_num = norm.translate(_BN_DIGITS_MAP).strip()
    if clean_num.isdigit():
        return int(clean_num)

    for token, num in ORDINAL_TO_NUM.items():
        t_norm = unicodedata.normalize("NFC", token).lower()
        if re.search(rf"(?:^|\s|[-–—:.]){re.escape(t_norm)}(?:$|\s|[-–—:.])", norm):
            return num

    m = re.search(
        r"(?:অধ্যায়|পরিচ্ছেদ|chapter|unit|module)\s*[-–—:.]?\s*([০-৯0-9]+)",
        norm,
    )
    if m:
        return int(m.group(1).translate(_BN_DIGITS_MAP))

    return None


def _detect_chapters_from_text_pages(pages_list: list[str]) -> list[dict]:
    """টেক্সট PDF-এর সব পৃষ্ঠা স্ক্যান করে অধ্যায়সমূহ ও তাদের শুরু-শেষ পৃষ্ঠা বের করে।"""
    total_pages = len(pages_list)
    if total_pages == 0:
        return []

    ord_keys = sorted(ORDINAL_TO_NUM.keys(), key=len, reverse=True)
    ord_pattern = "|".join(re.escape(unicodedata.normalize("NFC", k)) for k in ord_keys)

    pat_before = re.compile(
        rf"^\s*({ord_pattern})\s*(?:অধ্যায়|পরিচ্ছেদ)\s*[-–—:.]?\s*(.*)$",
        re.IGNORECASE,
    )
    pat_after = re.compile(
        rf"^\s*(?:অধ্যায়|পরিচ্ছেদ|Chapter|Unit)\s*[-–—:.]?\s*({ord_pattern})\s*[-–—:.]?\s*(.*)$",
        re.IGNORECASE,
    )

    raw_hits = []
    for p_idx, raw_txt in enumerate(pages_list, start=1):
        norm_txt = unicodedata.normalize("NFC", raw_txt or "")
        lines = [ln.strip() for ln in norm_txt.splitlines() if ln.strip()]
        for l_idx, line in enumerate(lines[:12]):
            if len(line) > 95:
                continue
            if re.search(r"[\.…]{3,}\s*[০-৯0-9]+\s*$", line):
                continue

            ch_num = None
            ch_title = ""
            m1 = pat_before.match(line)
            if m1:
                ch_num = _parse_chapter_number(m1.group(1))
                ch_title = m1.group(2).strip(" -–—:.")
            else:
                m2 = pat_after.match(line)
                if m2:
                    ch_num = _parse_chapter_number(m2.group(1))
                    ch_title = m2.group(2).strip(" -–—:.")

            if ch_num and 1 <= ch_num <= 50:
                if not ch_title and (l_idx + 1) < len(lines):
                    next_ln = lines[l_idx + 1]
                    if len(next_ln) <= 85 and not next_ln.isdigit():
                        ch_title = next_ln
                raw_hits.append(
                    {
                        "chapter_num": ch_num,
                        "title": ch_title,
                        "page": p_idx,
                    }
                )
                break

    if not raw_hits:
        return []

    by_chapter: dict[int, dict] = {}
    for hit in raw_hits:
        cnum = hit["chapter_num"]
        if cnum not in by_chapter or hit["page"] > by_chapter[cnum]["start_page"]:
            label = BN_ORDINAL_NAMES.get(cnum, f"অধ্যায় {cnum}")
            by_chapter[cnum] = {
                "chapter_num": cnum,
                "label": label,
                "title": hit["title"],
                "start_page": hit["page"],
                "end_page": total_pages,
            }

    sorted_chapters = sorted(by_chapter.values(), key=lambda x: x["start_page"])
    for idx in range(len(sorted_chapters) - 1):
        next_start = sorted_chapters[idx + 1]["start_page"]
        sorted_chapters[idx]["end_page"] = max(
            sorted_chapters[idx]["start_page"], next_start - 1
        )
    if sorted_chapters:
        sorted_chapters[-1]["end_page"] = total_pages

    return sorted_chapters


def _extract_toc_from_scanned_pdf(
    raw_bytes: bytes, total_pages: int, client
) -> list[dict]:
    """স্ক্যান করা ২০০-৩০০ পৃষ্ঠার বইয়ের প্রথম ১০ পৃষ্ঠা থেকে সূচিপত্র (TOC) পড়ে অধ্যায় তালিকা বানায়।"""
    try:
        reader = PdfReader(io.BytesIO(raw_bytes))
        writer = PdfWriter()
        scan_limit = min(10, total_pages)
        for idx in range(scan_limit):
            writer.add_page(reader.pages[idx])
        buf = io.BytesIO()
        writer.write(buf)
        toc_bytes = buf.getvalue()

        prompt = (
            "এই বইয়ের শুরুর পৃষ্ঠাগুলো থেকে সূচিপত্র (Table of Contents) খুঁজে বের করো। "
            "প্রতিটি অধ্যায়ের ক্রম নম্বর (chapter_num: 1, 2, 3...), অধ্যায়ের শিরোনাম (title) "
            "এবং PDF-এ অধ্যায়টি যে পৃষ্ঠা থেকে শুরু হয়েছে তার আনুমানিক পৃষ্ঠা নম্বর (start_page) "
            "নিচের JSON ফরম্যাটে রিটার্ন করো (অন্য কোনো লেখা লিখবে না): "
            '[{"chapter_num": 1, "title": "অধ্যায়ের নাম", "start_page": 1}]'
        )
        part = types.Part.from_bytes(
            data=toc_bytes, mime_type="application/pdf"
        )
        res = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=[part, prompt],
            config=types.GenerateContentConfig(temperature=0.1),
        )
        raw_text = (res.text or "").strip()
        json_match = re.search(r"\[.*\]", raw_text, re.DOTALL)
        if not json_match:
            return []

        items = json.loads(json_match.group(0))
        chapters = []
        for item in items:
            cnum = int(item.get("chapter_num", 0))
            spage = int(item.get("start_page", 0))
            if cnum >= 1 and 1 <= spage <= total_pages:
                label = BN_ORDINAL_NAMES.get(cnum, f"অধ্যায় {cnum}")
                chapters.append(
                    {
                        "chapter_num": cnum,
                        "label": label,
                        "title": str(item.get("title", "")).strip(),
                        "start_page": spage,
                        "end_page": total_pages,
                    }
                )

        chapters.sort(key=lambda x: x["start_page"])
        for idx in range(len(chapters) - 1):
            chapters[idx]["end_page"] = max(
                chapters[idx]["start_page"],
                chapters[idx + 1]["start_page"] - 1,
            )
        return chapters
    except Exception:
        return []


# --- ইউটিউব গান অনুসন্ধান ও প্লেয়ার ফাংশন ---

def _find_youtube_video(query: str) -> tuple[str | None, str]:
    """ইউটিউব থেকে গানের Video ID ও শিরোনাম খুঁজে বের করে।"""
    q_lower = query.lower()
    has_music_word = (
        "song" in q_lower or "music" in q_lower or "গান" in query
    )
    search_term = query if has_music_word else f"{query} song"
    encoded_q = urllib.parse.quote(search_term)
    yt_base = "https:" + "//www.youtube.com"
    search_url = f"{yt_base}/results?search_query={encoded_q}"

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
        pattern = r"(?:youtube\.com/watch\?v=|youtu\.be/)([a-zA-Z0-9_-]{11})"
        url_match = re.search(pattern, res.text or "")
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


def clean_text_for_speech(raw_text: str) -> str:
    text = re.sub(r"```[\s\S]*?```", " কোড স্ক্রিনে দেওয়া হয়েছে। ", raw_text)
    text = re.sub(r"\[([^\]]+)\]\([^\)]+\)", r"\1", text)
    text = re.sub(r"https?://\S+", "", text)
    text = re.sub(r"[*#`$>_~]", " ", text)
    return re.sub(r"\s+", " ", text).strip()[:1500]


async def _synthesize_edge_tts(text: str, voice: str, out_path: str):
    if edge_tts is None:
        return
    communicate = edge_tts.Communicate(text, voice)
    await communicate.save(out_path)


def generate_voice_reply(text: str, voice: str) -> bytes | None:
    if edge_tts is None:
        return None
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


def _vision_ocr_bytes(
    file_bytes: bytes, mime_type: str, client, prompt_text: str
) -> tuple[str, str]:
    """ছবি বা স্ক্যানড PDF অংশ থেকে Gemini Vision দিয়ে লেখা ও টেবিল পড়ে আনে।"""
    for attempt in range(1, 4):
        try:
            part = types.Part.from_bytes(data=file_bytes, mime_type=mime_type)
            res = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=[part, prompt_text],
                config=types.GenerateContentConfig(temperature=0.1),
            )
            return (res.text or "").strip()[:45000], "Vision OCR"
        except errors.ServerError:
            if attempt < 3:
                time.sleep(2)
            else:
                return "", "সার্ভার ব্যস্ত থাকায় OCR ব্যর্থ হয়েছে"
        except Exception as e:
            return "", f"ত্রুটি: {str(e)}"
    return "", "OCR ব্যর্থ হয়েছে"


def process_uploaded_file(uploaded_file, client) -> dict:
    """২০০-৩০০ পৃষ্ঠার PDF বই, ছবি (raw imageসহ), Word ও Excel লোড করে।"""
    file_bytes = uploaded_file.read()
    name = uploaded_file.name
    lower_name = name.lower()
    text_parts = []

    if lower_name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(file_bytes))
        total_pages = len(reader.pages)
        pages_list = []
        non_empty_chars = 0

        for page in reader.pages:
            p_txt = unicodedata.normalize(
                "NFC", (page.extract_text() or "").strip()
            )
            pages_list.append(p_txt)
            non_empty_chars += len(p_txt)

        if non_empty_chars >= 40:
            chapters = _detect_chapters_from_text_pages(pages_list)
            ch_info = f" • {len(chapters)}টি অধ্যায়" if chapters else ""
            mode_label = f"টেক্সট PDF • {total_pages} পৃষ্ঠা{ch_info}"
            preview_chunks = []
            char_sum = 0
            for idx, p_txt in enumerate(pages_list, start=1):
                if p_txt:
                    block = f"--- পৃষ্ঠা {idx} ---\n{p_txt}"
                    if char_sum + len(block) <= 45000:
                        preview_chunks.append(block)
                        char_sum += len(block)
                    else:
                        break
            full_or_preview = "\n\n".join(preview_chunks)
        else:
            chapters = _extract_toc_from_scanned_pdf(
                file_bytes, total_pages, client
            )
            ch_info = f" • {len(chapters)}টি অধ্যায়" if chapters else ""
            mode_label = f"স্ক্যানড PDF • {total_pages} পৃষ্ঠা{ch_info}"
            full_or_preview = ""

        return {
            "name": name,
            "kind": "pdf",
            "mode": mode_label,
            "total_pages": total_pages,
            "pages": pages_list,
            "chapters": chapters,
            "raw_bytes": file_bytes,
            "mime_type": "application/pdf",
            "text": full_or_preview,
        }

    elif lower_name.endswith((".png", ".jpg", ".jpeg", ".webp")):
        mime_map = {
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".webp": "image/webp",
        }
        ext = os.path.splitext(lower_name)[1]
        mime_type = mime_map.get(ext, "image/png")
        img_prompt = (
            "এই ছবির ভেতরের সব লেখা, শিরোনাম (স্কুলের নাম, বিষয়, সময়, বিষয় কোড, পূর্ণমান), "
            "১ থেকে শেষ পর্যন্ত সব প্রশ্ন ক্রমানুসারে, চারটি অপশন (ক, খ, গ, ঘ), "
            "বহুপদী (i, ii, iii) বিবৃতি, টেবিলের সব সারি-কলাম এবং কোনো চিত্র থাকলে "
            "চিত্রের প্রতিটি কোণ/সংখ্যা/অক্ষরের (যেমন ৩৫°, ০°, O, ক) নিখুঁত বিবরণ "
            "একটিও বাদ না দিয়ে বের করে দাও।"
        )
        text_out, _ = _vision_ocr_bytes(
            file_bytes, mime_type, client, img_prompt
        )
        return {
            "name": name,
            "kind": "image",
            "mode": "ছবি (Image + Vision OCR)",
            "total_pages": 1,
            "pages": [text_out],
            "chapters": [],
            "raw_bytes": file_bytes,
            "mime_type": mime_type,
            "text": text_out,
        }

    elif lower_name.endswith(".docx"):
        doc = Document(io.BytesIO(file_bytes))
        for para in doc.paragraphs:
            if para.text.strip():
                text_parts.append(para.text)
        for t_idx, table in enumerate(doc.tables, 1):
            rows_txt = []
            for row in table.rows:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                rows_txt.append(" | ".join(cells))
            if rows_txt:
                text_parts.append(
                    f"--- টেবিল {t_idx} ---\n" + "\n".join(rows_txt)
                )
        combined = "\n\n".join(text_parts)[:45000]
        return {
            "name": name,
            "kind": "docx",
            "mode": "Word ডকুমেন্ট",
            "total_pages": 1,
            "pages": [combined],
            "chapters": [],
            "raw_bytes": None,
            "mime_type": "",
            "text": combined,
        }

    elif lower_name.endswith(".xlsx"):
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        for sname in wb.sheetnames:
            ws = wb[sname]
            sheet_lines = [f"=== Sheet: {sname} ==="]
            for r_idx, row in enumerate(
                ws.iter_rows(values_only=True), start=1
            ):
                if r_idx > 25:
                    break
                if any(cell is not None for cell in row):
                    vals = [
                        "" if cell is None else str(cell) for cell in row
                    ]
                    sheet_lines.append(" | ".join(vals))
            text_parts.append("\n".join(sheet_lines))
        combined = "\n\n".join(text_parts)[:45000]
        return {
            "name": name,
            "kind": "xlsx",
            "mode": "Excel নমুনা/মডেল",
            "total_pages": len(wb.sheetnames),
            "pages": [combined],
            "chapters": [],
            "raw_bytes": None,
            "mime_type": "",
            "text": combined,
        }

    return {
        "name": name,
        "kind": "unknown",
        "mode": "অসমর্থিত ফাইল",
        "total_pages": 0,
        "pages": [],
        "chapters": [],
        "raw_bytes": None,
        "mime_type": "",
        "text": "",
    }


def _find_pdf_doc(filename: str = "") -> dict | None:
    docs = st.session_state.get("uploaded_docs_list", [])
    pdfs = [d for d in docs if d.get("kind") == "pdf"]
    if not pdfs:
        return None
    if filename:
        for d in reversed(pdfs):
            if filename.lower() in d.get("name", "").lower():
                return d
    return pdfs[-1]


# --- Word ডকুমেন্ট ফরম্যাটিং সহায়ক ফাংশন ---

def _set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_cell_borders(cell, color: str = "555555", sz: str = "4", val: str = "single"):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)


def _set_table_borderless(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def _set_section_columns(section, num_cols: int = 3, sep: bool = True, space_twips: int = 220):
    sectPr = section._sectPr
    for old in sectPr.findall(qn("w:cols")):
        sectPr.remove(old)
    cols = OxmlElement("w:cols")
    cols.set(qn("w:num"), str(num_cols))
    cols.set(qn("w:space"), str(space_twips))
    if sep and num_cols > 1:
        cols.set(qn("w:sep"), "1")
    sectPr.append(cols)


def _configure_compact_margins(section, margin_in: float = 0.45):
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.top_margin = Inches(margin_in)
    section.bottom_margin = Inches(margin_in)
    section.left_margin = Inches(margin_in)
    section.right_margin = Inches(margin_in)


def _recover_latex_escapes(text: str) -> str:
    """JSON পার্সিংয়ের সময় একক ব্যাকস্ল্যাশের কারণে \f, \t, \b নষ্ট হলে তা পুনরুদ্ধার করে।"""
    if not text:
        return ""
    t = str(text)
    t = t.replace("\x0crac", "\\frac")
    t = t.replace("\x08eta", "\\beta")
    t = re.sub(r"\t(imes|heta|riangle|ext|au)", r"\\t\1", t)
    t = re.sub(r"\r(ight|ho)", r"\\r\1", t)
    return t


def _fix_bangla_glitches(text: str) -> str:
    """বাংলা যুক্তাক্ষর ও LLM-এর অক্ষর বিভ্রাট (যেমন চিতры -> চিত্রে, ক োড -> কোড) ঠিক করে।"""
    if not text:
        return ""
    t = _recover_latex_escapes(text)
    t = unicodedata.normalize("NFC", t)
    # চি-কার বা ও-কারের আগে অপ্রত্যাশিত ফাঁকা স্থান দূর করা
    t = re.sub(r"\s+([ািীুূৃেৈোৌংঃঁ্])", r"\1", t)
    # LLM স্ক্রিপ্ট স্লিপ ও পুনঃপুনিক দশমিক (dot3 / \dot{3}) সংশোধন
    t = t.replace("চিতры", "চিত্রে").replace("চিতpe", "চিত্রে").replace("চিত্ৰে", "চিত্রে")
    t = t.replace("অনুপwn", "অনুপাতে").replace("পণিক", "পৌনঃপুনিক").replace("নিঃসংগত সেট", "নিশ্ছেদ সেট")
    # 0.3 (recurring), 0.3 (পুনিক), 0.45 (পুনিক ৫ এর উপর) জাতীয় লেখা থেকে পুনঃপুনিক চিহ্ন বসানো
    t = re.sub(r"([0-9০-৯])\s*\(\s*(?:recurring|পুনিক|পৌনঃপুনিক)\s*\)", lambda m: m.group(1) + "\u0307", t, flags=re.IGNORECASE)
    t = re.sub(r"\(\s*(?:recurring|পুনিক|পৌনঃপুনিক)\s+([0-9০-৯])(?:\s*এর\s*উপর)?\s*\)", lambda m: m.group(1) + "\u0307", t, flags=re.IGNORECASE)
    # ছিন্নভিন্ন পুনঃপুনিক সংখ্যা যেমন 0. dot3 বা 5.23dot4dot5 বা 25.0\dot{3}\dot{7} -> পরিচ্ছন্ন পুনঃপুনিক চিহ্ন বা OMML
    def _fix_dot_decimals(m):
        whole = m.group(0)
        # যদি $...$-এর ভেতরে না থাকে তবে পরিচ্ছন্ন পুনঃপুনিক চিহ্ন (combining dot above ̇) বসানো
        conv = re.sub(r"\\?dot\s*\{?([0-9০-৯])\}?", lambda x: x.group(1) + "\u0307", whole)
        conv = re.sub(r"\.\s+", ".", conv)
        return conv
    if "$" not in t:
        t = re.sub(r"[0-9০-৯]+\.[0-9০-৯\s\\dot\{\}]+", _fix_dot_decimals, t)
    else:
        # $...$-এর ভেতরে থাকলে নিশ্চিত করা যেন dot3 -> \dot{3} হয়
        def _fix_dollar_seg(m):
            seg = m.group(0)
            seg = re.sub(r"(?<!\\)\bdot\s*\{?([0-9])\}?", r"\\dot{\1}", seg)
            return seg
        t = re.sub(r"\$[^\$]+?\$", _fix_dollar_seg, t)
    return t


_SUPERSCRIPT_CHAR_MAP = {
    "0": "⁰", "1": "¹", "2": "²", "3": "³", "4": "⁴",
    "5": "⁵", "6": "⁶", "7": "⁷", "8": "⁸", "9": "⁹",
    "+": "⁺", "-": "⁻", "=": "⁼", "(": "⁽", ")": "⁾", "n": "ⁿ", "i": "ⁱ",
}

_SUBSCRIPT_CHAR_MAP = {
    "0": "₀", "1": "₁", "2": "₂", "3": "₃", "4": "₄",
    "5": "₅", "6": "₆", "7": "₇", "8": "₈", "9": "₉",
    "+": "₊", "-": "₋", "=": "₌", "(": "₍", ")": "₎",
    "a": "ₐ", "e": "ₑ", "h": "ₕ", "i": "ᵢ", "j": "ⱼ",
    "k": "ₖ", "l": "ₗ", "m": "ₘ", "n": "ₙ", "o": "ₒ",
    "p": "ₚ", "r": "ᵣ", "s": "ₛ", "t": "ₜ", "u": "ᵤ",
    "v": "ᵥ", "x": "ₓ",
}

_VULGAR_FRACTIONS = {
    ("1", "2"): "½", ("1", "3"): "⅓", ("2", "3"): "⅔",
    ("1", "4"): "¼", ("3", "4"): "¾", ("1", "5"): "⅕",
    ("2", "5"): "⅖", ("3", "5"): "⅗", ("4", "5"): "⅘",
    ("1", "6"): "⅙", ("5", "6"): "⅚", ("1", "8"): "⅛",
    ("3", "8"): "⅜", ("5", "8"): "⅝", ("7", "8"): "⅞",
}


def _format_clean_fraction(num_c: str, den_c: str) -> str:
    """যেকোনো ভগ্নাংশকে সুন্দর ও স্পষ্ট ফরম্যাটে সাজায় (যেমন 4/3 -> ⁴⁄₃, 1/3 -> ⅓)।"""
    if (num_c, den_c) in _VULGAR_FRACTIONS:
        return _VULGAR_FRACTIONS[(num_c, den_c)]
    if num_c.isdigit() and den_c.isdigit():
        sup_n = "".join(_SUPERSCRIPT_CHAR_MAP.get(ch, ch) for ch in num_c)
        sub_d = "".join(_SUBSCRIPT_CHAR_MAP.get(ch, ch) for ch in den_c)
        return f"{sup_n}⁄{sub_d}"
    num_fmt = f"({num_c})" if any(op in num_c for op in ("+", "-", " ")) else num_c
    den_fmt = f"({den_c})" if any(op in den_c for op in ("+", "-", " ")) else den_c
    return f"{num_fmt}/{den_fmt}"


_LATEX_SYMBOL_MAP = {
    r"\left": "",
    r"\right": "",
    r"\triangle": "△",
    r"\parallel": "∥",
    r"\approx": "≈",
    r"\degree": "°",
    r"\lambda": "λ",
    r"\times": "×",
    r"\theta": "θ",
    r"\alpha": "α",
    r"\gamma": "γ",
    r"\delta": "δ",
    r"\Delta": "Δ",
    r"\sigma": "σ",
    r"\omega": "ω",
    r"\angle": "∠",
    r"\infty": "∞",
    r"\cdot": "·",
    r"\prod": "∏",
    r"\beta": "β",
    r"\perp": "⊥",
    r"\cong": "≅",
    r"\circ": "°",
    r"\div": "÷",
    r"\sum": "∑",
    r"\phi": "φ",
    r"\sim": "∼",
    r"\leq": "≤",
    r"\geq": "≥",
    r"\neq": "≠",
    r"\pm": "±",
    r"\mp": "∓",
    r"\mu": "μ",
    r"\pi": "π",
    r"\le": "≤",
    r"\ge": "≥",
    r"\ne": "≠",
    r"\,": " ",
    r"\;": " ",
    r"\:": " ",
    r"\!": "",
}


OMML_NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'

_OMML_SYMBOLS = {
    # গণিত ও জ্যামিতি প্রতীক
    r"\pi": "π",
    r"\times": "×",
    r"\div": "÷",
    r"\pm": "±",
    r"\mp": "∓",
    r"\cdot": "·",
    r"\sum": "∑",
    r"\prod": "∏",
    r"\int": "∫",
    r"\oint": "∮",
    r"\partial": "∂",
    r"\nabla": "∇",
    r"\theta": "θ",
    r"\alpha": "α",
    r"\beta": "β",
    r"\gamma": "γ",
    r"\delta": "δ",
    r"\Delta": "Δ",
    r"\epsilon": "ε",
    r"\varepsilon": "ε",
    r"\zeta": "ζ",
    r"\eta": "η",
    r"\iota": "ι",
    r"\kappa": "κ",
    r"\sigma": "σ",
    r"\Sigma": "Σ",
    r"\mu": "μ",
    r"\nu": "ν",
    r"\xi": "ξ",
    r"\lambda": "λ",
    r"\Lambda": "Λ",
    r"\omega": "ω",
    r"\Omega": "Ω",
    r"\phi": "φ",
    r"\varphi": "φ",
    r"\Phi": "Φ",
    r"\psi": "ψ",
    r"\Psi": "Ψ",
    r"\rho": "ρ",
    r"\tau": "τ",
    r"\chi": "χ",
    r"\angle": "∠",
    r"\measuredangle": "∡",
    r"\triangle": "△",
    r"\perp": "⊥",
    r"\parallel": "∥",
    r"\cong": "≅",
    r"\sim": "∼",
    r"\simeq": "≃",
    r"\equiv": "≡",
    r"\propto": "∝",
    r"\leq": "≤",
    r"\le": "≤",
    r"\geq": "≥",
    r"\ge": "≥",
    r"\neq": "≠",
    r"\ne": "≠",
    r"\approx": "≈",
    r"\infty": "∞",
    r"\degree": "°",
    r"\circ": "°",
    r"\therefore": "∴",
    r"\because": "∵",
    r"\in": "∈",
    r"\notin": "∉",
    r"\subset": "⊂",
    r"\subseteq": "⊆",
    r"\supset": "⊃",
    r"\supseteq": "⊇",
    r"\cup": "∪",
    r"\cap": "∩",
    r"\emptyset": "∅",
    r"\forall": "∀",
    r"\exists": "∃",
    # পদার্থবিজ্ঞান ও রসায়ন তীর ও বিশেষ চিহ্ন
    r"\to": "→",
    r"\rightarrow": "→",
    r"\longrightarrow": "⟶",
    r"\leftarrow": "←",
    r"\longleftarrow": "⟵",
    r"\leftrightarrow": "↔",
    r"\rightleftharpoons": "⇌",
    r"\leftrightharpoons": "⇋",
    r"\Rightarrow": "⇒",
    r"\Leftarrow": "⇐",
    r"\Leftrightarrow": "⇔",
    r"\uparrow": "↑",
    r"\downarrow": "↓",
    r"\hbar": "ℏ",
    r"\AA": "Å",
    r"\angstrom": "Å",
    r"\ohm": "Ω",
    r"\celsius": "℃",
    r"\fahrenheit": "℉",
    r"\micro": "µ",
    r"\star": "★",
    r"\bullet": "•",
    r"\dots": "…",
    r"\ldots": "…",
    r"\cdots": "⋯",
    r"\vdots": "⋮",
    r"\ddots": "⋱",
    r"\mathbbN": "ℕ",
    r"\mathbbZ": "ℤ",
    r"\mathbbR": "ℝ",
    r"\mathbbQ": "ℚ",
    r"\mathbbC": "ℂ",
    r"\setminus": "∖",
    r"\implies": "⇒",
    r"\iff": "⇔",
    r"\circ": "∘",
    r"\union": "∪",
    r"\emptyset": "∅",
    r"\inf": "∞",
    r"\symdiff": "△",
}


def _xml_esc(txt: str) -> str:
    return (
        txt.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def _omml_run(txt: str, normal_text: bool = False) -> str:
    if not txt:
        return ""
    if normal_text:
        return (
            f'<m:r><m:rPr><m:nor/></m:rPr>'
            f'<m:t xml:space="preserve">{_xml_esc(txt)}</m:t></m:r>'
        )
    return f'<m:r><m:t xml:space="preserve">{_xml_esc(txt)}</m:t></m:r>'


class _LatexToOmmlParser:
    """গণিত, পদার্থবিজ্ঞান, রসায়ন (\\ce, \\xrightarrow, ভগ্নাংশ, রুট, আইসোটোপ, ঘাত-সাবস্ক্রিপ্ট)
    এবং পরিসংখ্যানের সব LaTeX সূত্রকে Microsoft Word-এর নেটিভ OMML XML-এ রূপান্তর করে।
    """

    def __init__(self, s: str):
        self.s = s.strip()
        self.pos = 0
        self.n = len(self.s)

    def _skip_ws(self):
        while self.pos < self.n and self.s[self.pos].isspace():
            self.pos += 1

    def _read_braced_str(self) -> str:
        self._skip_ws()
        if self.pos >= self.n:
            return ""
        if self.s[self.pos] != "{":
            ch = self.s[self.pos]
            self.pos += 1
            return ch
        depth = 0
        out = []
        while self.pos < self.n:
            ch = self.s[self.pos]
            self.pos += 1
            if ch == "{":
                depth += 1
                if depth > 1:
                    out.append(ch)
            elif ch == "}":
                depth -= 1
                if depth == 0:
                    return "".join(out)
                out.append(ch)
            else:
                out.append(ch)
        return "".join(out)

    def _read_bracketed_str(self) -> str:
        self._skip_ws()
        if self.pos >= self.n or self.s[self.pos] != "[":
            return ""
        self.pos += 1
        buf = []
        while self.pos < self.n and self.s[self.pos] != "]":
            buf.append(self.s[self.pos])
            self.pos += 1
        if self.pos < self.n and self.s[self.pos] == "]":
            self.pos += 1
        return "".join(buf)

    def _parse_group(self) -> str:
        self._skip_ws()
        if self.pos >= self.n:
            return ""
        if self.s[self.pos] == "{":
            inner = self._read_braced_str()
            return _LatexToOmmlParser(inner).parse()
        return self._parse_atom()

    def _parse_atom(self) -> str:
        self._skip_ws()
        if self.pos >= self.n:
            return ""
        ch = self.s[self.pos]

        if ch == "\\":
            self.pos += 1
            if self.pos >= self.n:
                return ""
            if not self.s[self.pos].isalpha():
                sym = self.s[self.pos]
                self.pos += 1
                if sym in (",", ";", ":", "!"):
                    return _omml_run(" ") if sym != "!" else ""
                return _omml_run(sym)

            start = self.pos
            while self.pos < self.n and self.s[self.pos].isalpha():
                self.pos += 1
            cmd = "\\" + self.s[start:self.pos]

            if cmd in (r"\left", r"\right"):
                self._skip_ws()
                if self.pos < self.n:
                    delim = self.s[self.pos]
                    self.pos += 1
                    if delim == ".":
                        return ""
                    if delim == "\\" and self.pos < self.n and self.s[self.pos] in "{}":
                        delim = self.s[self.pos]
                        self.pos += 1
                    return _omml_run(delim)
                return ""

            if cmd in (r"\frac", r"\dfrac", r"\tfrac"):
                num_omml = self._parse_group()
                den_omml = self._parse_group()
                return f"<m:f><m:num>{num_omml}</m:num><m:den>{den_omml}</m:den></m:f>"

            if cmd == r"\sqrt":
                deg_str = self._read_bracketed_str()
                rad_omml = self._parse_group()
                if deg_str:
                    deg_omml = _LatexToOmmlParser(deg_str).parse()
                    return f"<m:rad><m:deg>{deg_omml}</m:deg><m:e>{rad_omml}</m:e></m:rad>"
                return (
                    '<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr>'
                    f"<m:deg/><m:e>{rad_omml}</m:e></m:rad>"
                )

            # রসায়নের \ce{...} ম্যাক্রো সমর্থন (যেমন \ce{H2SO4 + 2NaOH -> Na2SO4 + 2H2O})
            if cmd == r"\ce":
                chem_raw = self._read_braced_str()
                chem_latex = _chem_formula_to_latex(chem_raw)
                return _LatexToOmmlParser(chem_latex).parse()

            # রসায়ন ও পদার্থবিজ্ঞানের প্রভাবকযুক্ত তীর \xrightarrow[below]{above} বা \xleftarrow
            if cmd in (r"\xrightarrow", r"\xleftarrow"):
                arrow_ch = "⟶" if cmd == r"\xrightarrow" else "⟵"
                below_txt = self._read_bracketed_str()
                above_txt = self._read_braced_str()
                if above_txt and below_txt:
                    ab = _LatexToOmmlParser(above_txt).parse()
                    bl = _LatexToOmmlParser(below_txt).parse()
                    return (
                        f"<m:limUpp><m:e><m:limLow><m:e>{_omml_run(arrow_ch)}</m:e>"
                        f"<m:lim>{bl}</m:lim></m:limLow></m:e><m:lim>{ab}</m:lim></m:limUpp>"
                    )
                if above_txt:
                    ab = _LatexToOmmlParser(above_txt).parse()
                    return f"<m:limUpp><m:e>{_omml_run(arrow_ch)}</m:e><m:lim>{ab}</m:lim></m:limUpp>"
                if below_txt:
                    bl = _LatexToOmmlParser(below_txt).parse()
                    return f"<m:limLow><m:e>{_omml_run(arrow_ch)}</m:e><m:lim>{bl}</m:lim></m:limLow>"
                return _omml_run(arrow_ch)

            if cmd in (r"\overline", r"\bar"):
                base_omml = self._parse_group()
                return f'<m:bar><m:barPr><m:pos m:val="top"/></m:barPr><m:e>{base_omml}</m:e></m:bar>'

            if cmd in (r"\vec", r"\hat", r"\dot", r"\ddot"):
                accent_map = {
                    r"\vec": "⃗",
                    r"\hat": "̂",
                    r"\dot": "˙",
                    r"\ddot": "̈",
                }
                accent_ch = accent_map[cmd]
                base_omml = self._parse_group()
                return f'<m:acc><m:accPr><m:chr m:val="{accent_ch}"/></m:accPr><m:e>{base_omml}</m:e></m:acc>'

            if cmd == r"\mathbb":
                bb_inner = self._read_braced_str().strip()
                bb_map = {"N": "ℕ", "Z": "ℤ", "R": "ℝ", "Q": "ℚ", "C": "ℂ"}
                return _omml_run(bb_map.get(bb_inner, bb_inner))

            if cmd in (r"\text", r"\mathrm", r"\mathbf", r"\mathit", r"\operatorname", r"\unit"):
                txt_inner = self._read_braced_str()
                return _omml_run(txt_inner, normal_text=True)

            if cmd in (
                r"\sin", r"\cos", r"\tan", r"\cot", r"\sec", r"\csc",
                r"\log", r"\ln", r"\lim", r"\max", r"\min", r"\exp",
            ):
                return _omml_run(cmd[1:], normal_text=True)

            if cmd in _OMML_SYMBOLS:
                return _omml_run(_OMML_SYMBOLS[cmd])

            return _omml_run(cmd[1:])

        if ch == "{":
            return self._parse_group()

        self.pos += 1
        return _omml_run(ch)

    def _parse_factor(self) -> str:
        base = self._parse_atom()
        if not base:
            return ""
        sup = None
        sub = None
        while True:
            self._skip_ws()
            if self.pos < self.n and self.s[self.pos] == "^" and sup is None:
                self.pos += 1
                sup = self._parse_group()
            elif self.pos < self.n and self.s[self.pos] == "_" and sub is None:
                self.pos += 1
                sub = self._parse_group()
            else:
                break

        if sup is not None and sub is not None:
            return f"<m:sSubSup><m:e>{base}</m:e><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup></m:sSubSup>"
        if sup is not None:
            return f"<m:sSup><m:e>{base}</m:e><m:sup>{sup}</m:sup></m:sSup>"
        if sub is not None:
            return f"<m:sSub><m:e>{base}</m:e><m:sub>{sub}</m:sub></m:sSub>"
        return base

    def parse(self) -> str:
        parts = []
        while self.pos < self.n:
            self._skip_ws()
            if self.pos >= self.n:
                break
            frag = self._parse_factor()
            if frag:
                parts.append(frag)
        return "".join(parts)


def latex_to_omml_element(latex_expr: str):
    """LaTeX রাশিকে Word-এর আসল নেটিভ Equation (m:oMath) XML এলিমেন্টে রূপান্তর করে।"""
    cleaned = _recover_latex_escapes(latex_expr).strip()
    inner_xml = _LatexToOmmlParser(cleaned).parse()
    omath_xml = f"<m:oMath {OMML_NS}>{inner_xml}</m:oMath>"
    return parse_xml(omath_xml)


def _chem_formula_to_latex(chem_str: str) -> str:
    """রসায়নের সংকেত ও বিক্রিয়াকে (যেমন H2SO4, CaCO3, Fe^3+, SO4^2-, ->, <=>)
    সঠিক LaTeX সাবস্ক্রিপ্ট ও সুপারস্ক্রিপ্টে রূপান্তর করে।
    """
    t = chem_str.strip()
    t = t.replace("<=>", " \rightleftharpoons ").replace("<->", " \rightleftharpoons ")
    t = t.replace("->", " \rightarrow ").replace("<-", " \leftarrow ")
    # আয়ন চার্জ যেমন ^{2+}, ^2+, ^-, ^+
    t = re.sub(r"([A-Za-z0-9\)])\^([2-9]?[+-])", r"\1^{\2}", t)
    # রাসায়নিক সংকেতের পরমাণু সংখ্যা (যেমন H2O -> H_{2}O, CO3 -> CO_{3}), তবে সহগ (2NaOH) নয়
    t = re.sub(r"([A-Za-z\)])([0-9]+)", r"\1_{\2}", t)
    return t


def _plain_math_to_latex(text: str) -> str:
    """মডেল যদি $...$ বা \frac/\sqrt ছাড়া সাধারণ ইংরেজি অক্ষরে গণিত, সেট, পদার্থবিজ্ঞান বা রসায়ন লেখে
    (যেমন 'union', 'cap', 'emptyset', 'inf', 'times', 'symmetric_diff', 'sqrt(1-x^2)', 'cuberoot(8)'),
    তবে সেটিকে স্বয়ংক্রিয়ভাবে LaTeX-এ রূপান্তর করে যাতে Word-এর আসল নেটিভ OMML Equation তৈরি হয়।
    """
    t = text.strip()
    if not t:
        return t
    if re.search(r"[\u0980-\u09FF]", t):
        return t

    # রসায়নের বিক্রিয়া বা সংকেত শনাক্তকরণ (যেমন H2SO4, CO2, NH3, Ca(OH)2, ->, <=>)
    if "->" in t or "<=>" in t or re.search(r"\b(?:H2O|H2SO4|HCl|HNO3|NaOH|NaCl|CO2|NH3|CH4|CaCO3|O2|N2|H2|Cl2|Fe2O3|KMnO4|K2Cr2O7)\b", t):
        return _chem_formula_to_latex(t)

    # cuberoot(...), 4throot(...), sqrt(...)
    t = re.sub(r"\bcuberoot\s*\(([^\)]+)\)", r"\\sqrt[3]{\1}", t)
    t = re.sub(r"\b4throot\s*\(([^\)]+)\)", r"\\sqrt[4]{\1}", t)
    t = re.sub(r"\bsqrt\s*\(([^\)]+)\)", r"\\sqrt{\1}", t)

    # root(...) -> \sqrt{...}
    while re.search(r"\broot\s*\(", t):
        m = re.search(r"\broot\s*\(", t)
        start = m.start()
        open_idx = m.end() - 1
        depth = 0
        end_idx = open_idx
        while end_idx < len(t):
            if t[end_idx] == "(":
                depth += 1
            elif t[end_idx] == ")":
                depth -= 1
                if depth == 0:
                    break
            end_idx += 1
        inner = t[open_idx + 1 : end_idx]
        t = t[:start] + f"\\sqrt{{{inner}}}" + t[end_idx + 1 :]

    # root 3 বা root3 -> \sqrt{3}
    t = re.sub(r"\broot\s*([0-9]+|[a-zA-Z])", r"\\sqrt{\1}", t)

    # প্লেইন ইংরেজি সেট ও গণিত প্রতীক রূপান্তর
    t = re.sub(r"\bplus-minus\b", r"\\pm ", t)
    t = re.sub(r"\b(?:infinity|inf)\b", r"\\infty ", t)
    t = re.sub(r"\b(?:emptyset|empty)\b", r"\\emptyset ", t)
    t = re.sub(r"\b(?:intersect|cap)\b", r"\\cap ", t)
    t = re.sub(r"\bunion\b", r"\\cup ", t)
    t = re.sub(r"\bsubset\b", r"\\subset ", t)
    t = re.sub(r"\b(?:cross|times)\b", r"\\times ", t)
    t = re.sub(r"\bsymmetric_diff\b", r"\\triangle ", t)
    t = re.sub(r"\bin\b", r"\\in ", t)
    t = re.sub(r"(?<=[A-Z0-9\)])\s+U\s+(?=[A-Z0-9\(])", r" \\cup ", t)
    t = t.replace("<=", r" \\leq ").replace(">=", r" \\geq ")

    # সেট নোটেশন R, N, Z, Q -> \mathbb{R}, \mathbb{N}, \mathbb{Z}, \mathbb{Q}
    for bb_ch in ("R", "N", "Z", "Q"):
        t = re.sub(rf"(?<=\\in)\s*{bb_ch}\b", rf" \\mathbb{{{bb_ch}}}", t)
        t = re.sub(rf"(?<=∈)\s*{bb_ch}\b", rf" \\mathbb{{{bb_ch}}}", t)
        t = re.sub(rf"\b{bb_ch}(?=\s*->)", rf"\\mathbb{{{bb_ch}}}", t)
        t = re.sub(rf"(?<=->)\s*{bb_ch}\b", rf" \\mathbb{{{bb_ch}}}", t)
    t = t.replace("->", r" \\to ")

    # pi, theta, alpha, beta, gamma, delta, omega, lambda, sigma, mu, deg
    for sym_word in ("pi", "theta", "alpha", "beta", "gamma", "delta", "omega", "lambda", "sigma", "mu", "rho", "tau"):
        t = re.sub(rf"\b{sym_word}\b", rf"\\{sym_word} ", t)
    t = re.sub(r"\bdeg\b", r"^\\circ ", t)
    t = t.replace("*", r" \\times ")

    # d1, d2, f1, f2, v1, v2, m1, m2 -> d_1, d_2, f_1, f_2
    t = re.sub(r"\b([a-zA-Z])([1-9])\b", r"\1_\2", t)

    # সরল ভগ্নাংশ যেমন 1/2, 3/4, \sqrt{3}/4, b/4, na^2/4, 180/n, 360/n -> \frac{num}{den}
    frac_pat = re.compile(
        r"(\\sqrt(?:\[[^\]]+\])?\{[^}]+\}|\([^\)]+\)|[a-zA-Z0-9_\^\{\}]+)\s*/\s*(\([^\)]+\)|[a-zA-Z0-9_\^\{\}]+)"
    )
    t = frac_pat.sub(r"\\frac{\1}{\2}", t)

    return t

def _split_mixed_text_and_math(text: str) -> list[tuple[bool, str]]:
    """একই বাক্যে বাংলা ও গণিত/পদার্থ/রসায়ন/পরিসংখ্যানের সূত্র মিশে থাকলে
    গাণিতিক ও বৈজ্ঞানিক অংশগুলো আলাদা করে OMML ইকুয়েশনের জন্য চিহ্নিত করে।
    """
    raw_segs = re.split(r"(\$\$[^\$]+?\$\$|\$[^\$]+?\$)", text)
    result: list[tuple[bool, str]] = []

    plain_math_re = re.compile(
        r"("
        r"\b(?:cuberoot|4throot|sqrt)\s*\([^\)]+\)"
        r"|\b(?:emptyset|empty|infinity|inf|plus-minus|union|cap|symmetric_diff)\b"
        r"|\{[^\}]+(?:\b(?:in|subset|intersect|union|cap|U|R|N|Z|Q)\b|[∈⊂∪∩ℝℕℤℚ\\leq\\geq])[^\}]*\}"
        r"|[A-Z]\s+(?:U|union|cap|intersect|subset|cross|times|symmetric_diff|\\setminus)\s+[A-Z]"
        r"|(?:[0-9]+\s+)?\broot\s*(?:\([^\)]+\)|\d+|[a-zA-Z])(?:\s*/\s*\d+)?(?:\s*[a-zA-Z0-9_\^]+)?"
        r"|(?:\([^\)]+\)|[a-zA-Z0-9_\^]+)\s*/\s*(?:\([^\)]+\)|[a-zA-Z0-9_\^]+)"
        r"|(?:[a-zA-Z0-9]+\s+)?\b(?:pi|theta|alpha|beta|gamma|delta|omega|lambda|sigma|mu)\b(?:\s*(?:[a-zA-Z0-9_\^\(\)\+\-\*/]|\b(?:pi|theta|sin|cos|tan|cot)\b))*"
        r"|[a-zA-Z0-9\)]+\^[\-\+]?[0-9a-zA-Z\{\}]+(?:\s*[\+\-\*/]\s*[a-zA-Z0-9_\^\{\}]+)*"
        r"|(?:[0-9]*[A-Z][a-z]?(?:\([^\)]+\))?[0-9]*){2,}(?:\s*(?:\+|->|<=>)\s*(?:[0-9]*[A-Z][a-z]?(?:\([^\)]+\))?[0-9]*)+)*"
        r"|\b(?:H2O|H2SO4|HCl|HNO3|NaOH|NaCl|CO2|NH3|CH4|CaCO3|O2|N2|H2|Cl2)\b"
        r"|\b[a-zA-Z][1-9]\b(?:\s+[a-zA-Z][1-9]\b)*"
        r")"
    )

    for seg in raw_segs:
        if not seg:
            continue
        if seg.startswith("$$") and seg.endswith("$$") and len(seg) >= 4:
            result.append((True, seg[2:-2]))
            continue
        if seg.startswith("$") and seg.endswith("$") and len(seg) >= 2:
            result.append((True, seg[1:-1]))
            continue

        if not re.search(r"[\u0980-\u09FF]", seg):
            has_math = bool(
                re.search(
                    r"(\\(?:frac|dfrac|sqrt|ce|xrightarrow|xleftarrow|pi|times|div|pm|sum|int|theta|alpha|beta|gamma|delta|Delta|omega|Omega|lambda|sigma|mu|angle|triangle|degree|circ|leq|geq|neq|overline|bar|vec|dot|ddot|mathbb|dots|ldots|cdots|emptyset|cap|cup|union|subset|setminus|in|infty|inf|symdiff)|\b(?:root|cuberoot|4throot|sqrt|emptyset|empty|union|cap|intersect|subset|cross|times|symmetric_diff|infinity|inf|plus-minus|in|pi|theta|omega|lambda|sigma|H2O|H2SO4|HCl|HNO3|NaOH|NaCl|CO2|NH3|CH4|CaCO3)\b|[a-zA-Z0-9\)]\^[\-\+]?[0-9a-zA-Z\{\(]|[a-zA-Z0-9\)]_[0-9a-zA-Z\{\(]|\b[a-zA-Z][1-9]\b|[a-zA-Z0-9\)]\s*/\s*[a-zA-Z0-9\(]|->|<=>)",
                    seg,
                )
            )
            if has_math:
                result.append((True, _plain_math_to_latex(seg)))
            else:
                result.append((False, seg))
            continue

        pos = 0
        for m in plain_math_re.finditer(seg):
            if m.start() > pos:
                result.append((False, seg[pos : m.start()]))
            math_cand = m.group(0).strip()
            result.append((True, _plain_math_to_latex(math_cand)))
            pos = m.end()
        if pos < len(seg):
            result.append((False, seg[pos:]))

    return result


def _add_styled_run(
    para,
    text: str,
    size_pt: float = 9.5,
    bold: bool = False,
    italic: bool = False,
    color_rgb: tuple | None = None,
):
    """বাংলা লেখা এবং গণিত, পদার্থ, রসায়ন ও পরিসংখ্যানের সব সূত্রকে সরাসরি
    Microsoft Word-এর আসল নেটিভ Equation (m:oMath) আকারে যুক্ত করে।
    """
    cleaned_text = _fix_bangla_glitches(text)
    if not cleaned_text:
        return None

    chunks = _split_mixed_text_and_math(cleaned_text)
    last_run = None

    for is_math, inner in chunks:
        if not inner:
            continue
        if is_math:
            try:
                omath_el = latex_to_omml_element(inner)
                para._p.append(omath_el)
                continue
            except Exception:
                pass

        run = para.add_run(inner)
        run.font.name = "Kalpurush"
        run._element.rPr.rFonts.set(qn("w:cs"), "Kalpurush")
        run.font.size = Pt(size_pt)
        run.bold = bold
        run.italic = italic
        if color_rgb:
            run.font.color.rgb = RGBColor(*color_rgb)
        last_run = run

    return last_run


def _sanitize_matplotlib_code(code_str: str) -> str:
    """Matplotlib চিত্রে বাংলা ফন্ট না থাকায় যেন বক্স (□□□□) না আসে, সেজন্য
    যেকোনো বাংলা অক্ষর ও সংখ্যাকে ইংরেজি/গণিত প্রতীকে রূপান্তর করে।
    """
    s = unicodedata.normalize("NFC", code_str or "")
    s = s.translate(_BN_DIGITS_MAP)
    for bn_word, en_word in _DIAGRAM_BN_TO_EN:
        s = s.replace(bn_word, en_word)
    # অবশিষ্ট কোনো বাংলা ইউনিকোড ব্লক (0980-09FF) থাকলে সরানো যাতে তোফু বক্স না আসে
    s = re.sub(r"[\u0980-\u09FF]+", "", s)
    return s


def _extract_en_numbers(text: str) -> list[str]:
    """বাংলা বা ইংরেজি লেখা থেকে সব সংখ্যা ইংরেজি ডিজিটে বের করে আনে।"""
    norm = unicodedata.normalize("NFC", text or "").translate(_BN_DIGITS_MAP)
    return re.findall(r"\d+(?:\.\d+)?", norm)


def _auto_generate_geometry_diagram(q: dict, out_png: str, q_index: int = 1) -> bool:
    """প্রশ্নে 'চিত্রে' উল্লেখ থাকলে বা পদার্থবিজ্ঞান (বর্তনী, তরঙ্গ, লেন্স, বেগ-সময় লেখচিত্র),
    রসায়ন (পরমাণু মডেল, শক্তি স্তর, টাইট্রেশন বক্ররেখা), পরিসংখ্যান (আয়তলেখ, গণসংখ্যা বহুভুজ, অজিভ রেখা),
    অর্থনীতি (DD'/SS', PPC, TU/MU) ও জ্যামিতির চিত্র থাকলে স্বয়ংক্রিয়ভাবে সঠিক চিত্র আঁকে।
    """
    combined = unicodedata.normalize(
        "NFC",
        f"{q.get('stimulus_title', '')} {q.get('stimulus_text', '')} {q.get('question_text', '')}",
    )
    has_explicit_fig = ("চিত্র" in combined) or bool(q.get("stimulus_diagram_code"))

    geo_keywords = ("সমকোণী", "সমবাহু", "ত্রিভুজ", "বৃত্তকলা", "বৃত্ত", "আয়ত", "আয়ত", "সামান্তরিক", "সিলিন্ডার", "বেলন", "কোণক", "বর্গক্ষেত্র", "রম্বস")
    econ_keywords = ("চাহিদা", "জোগান", "যোগান", "ভারসাম্য", "উপযোগ", "উৎপাদন সম্ভাবনা", "রেখাদ্বয়")
    phys_keywords = ("বর্তনী", "রোধ", "তড়িৎ", "বিভব", "তরঙ্গ", "কম্পাঙ্ক", "বিস্তার", "বেগ-সময়", "সরণ-সময়", "ত্বরণ", "লেন্স", "দর্পণ", "প্রিজম", "ভেক্টর", "বল")
    chem_keywords = ("পরমাণু", "ইলেকট্রন", "শক্তিস্তর", "বোর", "রাদারফোর্ড", "তাপোৎপাদী", "তাপহারী", "সক্রিয়ণ শক্তি", "বিক্রিয়া হার", "টাইট্রেশন", "pH")
    stat_keywords = ("আয়তলেখ", "গণসংখ্যা বহুভুজ", "অজিভ", "ক্রমযোজিত গণসংখ্যা", "শ্রেণিব্যাপ্তি", "শ্রেণিমধ্যমান", "পাইচিত্র")

    has_geo = any(k in combined for k in geo_keywords)
    has_econ = any(k in combined for k in econ_keywords)
    has_phys = any(k in combined for k in phys_keywords)
    has_chem = any(k in combined for k in chem_keywords)
    has_stat = any(k in combined for k in stat_keywords)

    # সেট ও ফাংশন অধ্যায়ের উপযোগী চিত্র (ভেনচিত্র, তীরচিত্র/Arrow Mapping, ফাংশন লেখচিত্র) শনাক্তকরণ
    venn_keywords = ("ভেনচিত্র", "ভেন চিত্র", "সার্বিক সেট", "ছেদ সেট", "সংযোগ সেট", "পূরক সেট", "নিশ্ছেদ সেট")
    mapping_keywords = ("তীরচিত্র", "তীর চিত্র", "ডোমেন", "কো-ডোমেন", "এক-এক ফাংশন", "সার্বেক", "অন্বয়")
    graph_keywords = ("লেখচিত্র", "পরাবৃত্ত", "বৃত্তের সমীকরণ", "সরলরেখার লেখ")

    has_venn = any(k in combined for k in venn_keywords)
    has_mapping = any(k in combined for k in mapping_keywords)
    has_func_graph = any(k in combined for k in graph_keywords)

    # কেবল বিশুদ্ধ সংখ্যা/আবৃত্ত দশমিক প্রশ্নে অপ্রাসঙ্গিক চিত্র আঁকা বন্ধ রাখা
    pure_num_keywords = ("আবৃত্ত", "পৌনঃপুনিক", "অমূলদ", "মূলদ", "বাস্তব সংখ্যা", "ভগ্নাংশ", "ল.সা.গু", "গ.সা.গু")
    if not q.get("stimulus_diagram_code") and not (has_venn or has_mapping or has_func_graph):
        if any(k in combined for k in pure_num_keywords):
            return False

    if not has_explicit_fig:
        if not (has_geo or has_econ or has_phys or has_chem or has_stat or has_venn or has_mapping or has_func_graph) or (q_index % 6 != 0):
            return False

    nums = _extract_en_numbers(combined)
    opts_joined = " ".join(str(x) for x in (q.get("options") or []))
    opt_nums = _extract_en_numbers(opts_joined)

    plt.close("all")
    fig, ax = plt.subplots(figsize=(2.45, 2.05), dpi=180)
    try:
        import numpy as np
        import matplotlib.patches as patches

        # === ০. সেট ও ফাংশন (ভেনচিত্র, তীরচিত্র/Arrow Mapping, ফাংশন লেখচিত্র) ===
        if (has_venn or has_mapping or has_func_graph) and not has_geo and not has_phys:
            if has_venn:
                ax.add_patch(patches.Rectangle((-2.2, -1.4), 4.4, 2.8, facecolor="#F8FAFC", edgecolor="#111827", lw=1.4))
                ax.text(1.95, 1.15, "U", fontsize=8.5, fontweight="bold")
                c_a = patches.Circle((-0.55, 0.0), 0.95, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4, alpha=0.65)
                c_b = patches.Circle((0.55, 0.0), 0.95, facecolor="#FCE7F3", edgecolor="#9D174D", lw=1.4, alpha=0.65)
                ax.add_patch(c_a)
                ax.add_patch(c_b)
                ax.text(-0.95, 0.65, "A", fontsize=8.5, fontweight="bold", color="#1E3A8A")
                ax.text(0.85, 0.65, "B", fontsize=8.5, fontweight="bold", color="#9D174D")
                ax.text(-0.85, -0.1, "1, 3", ha="center", fontsize=7.5, fontweight="bold")
                ax.text(0.0, -0.1, "2, 4", ha="center", fontsize=7.5, fontweight="bold")
                ax.text(0.85, -0.1, "5, 6", ha="center", fontsize=7.5, fontweight="bold")
                ax.set_xlim(-2.4, 2.4)
                ax.set_ylim(-1.6, 1.6)
            elif has_mapping:
                e_a = patches.Ellipse((-1.1, 0), 1.15, 2.5, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4)
                e_b = patches.Ellipse((1.1, 0), 1.15, 2.5, facecolor="#FEF3C7", edgecolor="#92400E", lw=1.4)
                ax.add_patch(e_a)
                ax.add_patch(e_b)
                ax.text(-1.1, 1.42, "A", ha="center", fontsize=8.5, fontweight="bold", color="#1E3A8A")
                ax.text(1.1, 1.42, "B", ha="center", fontsize=8.5, fontweight="bold", color="#92400E")
                ys_pts = [0.65, 0.0, -0.65]
                for idx_p, yp in enumerate(ys_pts, start=1):
                    ax.plot(-1.1, yp, "ko", markersize=3.5)
                    ax.plot(1.1, yp, "ko", markersize=3.5)
                    ax.text(-1.32, yp, str(idx_p), ha="right", va="center", fontsize=7.5, fontweight="bold")
                    ax.text(1.32, yp, str(idx_p * 2), ha="left", va="center", fontsize=7.5, fontweight="bold")
                    ax.annotate("", xy=(0.98, yp), xytext=(-0.98, yp), arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.2))
                ax.set_xlim(-2.0, 2.0)
                ax.set_ylim(-1.6, 1.75)
            else:
                # ফাংশন লেখচিত্র (যেমন f(x) = x^2 বা সরলরেখা)
                ax.axhline(0, color="#111827", lw=1.2)
                ax.axvline(0, color="#111827", lw=1.2)
                xs = np.linspace(-1.8, 1.8, 120)
                ys = xs ** 2 - 0.8
                ax.plot(xs, ys, color="#1E3A8A", lw=1.6)
                ax.text(1.85, -0.25, "X", fontsize=8, fontweight="bold")
                ax.text(0.12, 2.3, "Y", fontsize=8, fontweight="bold")
                ax.text(-0.22, -0.25, "O", fontsize=8, fontweight="bold")
                ax.set_xlim(-2.2, 2.2)
                ax.set_ylim(-1.2, 2.6)

        # === ১. পদার্থবিজ্ঞান (বর্তনী, তরঙ্গ, বেগ-সময় লেখচিত্র, লেন্স) ===
        if has_phys and not has_geo:
            if "বর্তনী" in combined or "রোধ" in combined:
                r1 = nums[0] if len(nums) >= 1 else "4"
                r2 = nums[1] if len(nums) >= 2 else "6"
                v_val = nums[2] if len(nums) >= 3 else "12"
                # আয়তাকার সার্কিট লুপ
                ax.plot([0, 0, 1.1], [0, 1.8, 1.8], color="#111827", lw=1.4)
                ax.plot([2.5, 3.6, 3.6, 0], [1.8, 1.8, 0, 0], color="#111827", lw=1.4)
                # R1 ও R2 রোধ বক্স
                ax.add_patch(patches.Rectangle((1.1, 1.62), 0.55, 0.36, facecolor="#FEF3C7", edgecolor="#1E3A8A", lw=1.3))
                ax.add_patch(patches.Rectangle((1.95, 1.62), 0.55, 0.36, facecolor="#FEF3C7", edgecolor="#1E3A8A", lw=1.3))
                ax.plot([1.65, 1.95], [1.8, 1.8], color="#111827", lw=1.4)
                ax.text(1.37, 2.1, f"R1={r1}Ω", ha="center", fontsize=7.5, fontweight="bold")
                ax.text(2.22, 2.1, f"R2={r2}Ω", ha="center", fontsize=7.5, fontweight="bold")
                # ব্যাটারি প্রতীক নিচে
                ax.plot([1.65, 1.65], [-0.25, 0.25], color="#DC2626", lw=2.0)
                ax.plot([1.95, 1.95], [-0.14, 0.14], color="#111827", lw=2.0)
                ax.text(1.8, -0.52, f"V = {v_val} V", ha="center", fontsize=8, fontweight="bold", color="#DC2626")
                ax.set_xlim(-0.4, 4.0)
                ax.set_ylim(-0.75, 2.5)

            elif "তরঙ্গ" in combined or "কম্পাঙ্ক" in combined or "বিস্তার" in combined:
                x = np.linspace(0, 4 * np.pi, 200)
                y = np.sin(x)
                ax.axhline(0, color="#111827", lw=1.2)
                ax.axvline(0, color="#111827", lw=1.2)
                ax.plot(x, y, color="#1E3A8A", lw=1.6)
                ax.plot([np.pi / 2, np.pi / 2], [0, 1.0], color="#DC2626", ls="--", lw=1.1)
                ax.text(np.pi / 2 + 0.3, 0.55, "A", fontsize=8, fontweight="bold", color="#DC2626")
                ax.text(2 * np.pi, -0.35, "λ", fontsize=8.5, fontweight="bold")
                ax.set_xlim(-0.5, 4 * np.pi + 0.5)
                ax.set_ylim(-1.4, 1.4)

            elif "লেন্স" in combined or "দর্পণ" in combined:
                ax.axhline(0, color="#111827", lw=1.2)
                # উত্তল লেন্স
                lens = patches.Ellipse((0, 0), 0.45, 2.4, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4)
                ax.add_patch(lens)
                ax.plot([-2.2, 0, 2.2], [0.8, 0.8, -0.8], color="#DC2626", lw=1.2)
                ax.plot([-2.2, 2.2], [0.8, -0.8], color="#DC2626", lw=1.2)
                ax.plot([-1.1, 1.1], [0, 0], "ko", markersize=3)
                ax.text(-1.1, -0.3, "F", ha="center", fontsize=8, fontweight="bold")
                ax.text(1.1, -0.3, "F'", ha="center", fontsize=8, fontweight="bold")
                ax.text(0.1, -0.3, "O", fontsize=8, fontweight="bold")
                ax.set_xlim(-2.5, 2.5)
                ax.set_ylim(-1.5, 1.5)

            else:
                # বেগ-সময় (v-t) বা সরণ-সময় (s-t) লেখচিত্র
                ax.plot([0, 0, 4.0], [3.2, 0, 0], color="#111827", lw=1.4)
                ax.plot([0, 1.5, 3.0, 3.8], [0, 2.4, 2.4, 0], color="#1E3A8A", lw=1.7)
                ax.text(-0.25, 3.1, "v", fontsize=8.5, fontweight="bold")
                ax.text(-0.25, -0.25, "O", fontsize=8.5, fontweight="bold")
                ax.text(4.05, -0.08, "t", fontsize=8.5, fontweight="bold")
                ax.text(0.65, 1.4, "A", fontsize=8, fontweight="bold")
                ax.text(2.2, 2.55, "B", fontsize=8, fontweight="bold")
                ax.text(3.55, 1.3, "C", fontsize=8, fontweight="bold")
                ax.set_xlim(-0.5, 4.4)
                ax.set_ylim(-0.5, 3.6)

        # === ২. রসায়ন (পরমাণু শক্তিস্তর, তাপোৎপাদী/তাপহারী বিক্রিয়া লেখচিত্র) ===
        elif has_chem and not has_geo:
            if "পরমাণু" in combined or "ইলেকট্রন" in combined or "শক্তিস্তর" in combined or "বোর" in combined:
                ax.plot(0, 0, "ro", markersize=6)
                ax.text(0, -0.22, "+", color="white", ha="center", va="center", fontsize=7, fontweight="bold")
                for rad, lbl in [(0.7, "n=1 (K)"), (1.25, "n=2 (L)"), (1.8, "n=3 (M)")]:
                    c = patches.Circle((0, 0), rad, fill=False, edgecolor="#1E3A8A", lw=1.2, ls="--" if rad > 1.3 else "-")
                    ax.add_patch(c)
                    ax.text(rad * 0.72, rad * 0.72, lbl, fontsize=6.8, fontweight="bold", color="#1E3A8A")
                ax.set_xlim(-2.1, 2.3)
                ax.set_ylim(-2.0, 2.0)
            else:
                # বিক্রিয়ার শক্তি লেখচিত্র (Activation Energy)
                ax.plot([0, 0, 4.0], [3.2, 0, 0], color="#111827", lw=1.4)
                x = np.linspace(0.3, 3.6, 120)
                y = 1.6 + 1.3 * np.exp(-((x - 1.7) ** 2) / 0.35) - 0.35 * x
                ax.plot(x, y, color="#9D174D", lw=1.7)
                ax.text(-0.25, 3.1, "E", fontsize=8.5, fontweight="bold")
                ax.text(3.8, -0.25, "Reaction", ha="right", fontsize=7.5, fontweight="bold")
                ax.text(1.7, 2.75, "Ea", ha="center", fontsize=8, fontweight="bold", color="#9D174D")
                ax.set_xlim(-0.5, 4.3)
                ax.set_ylim(-0.5, 3.5)

        # === ৩. পরিসংখ্যান (আয়তলেখ, গণসংখ্যা বহুভুজ, অজিভ রেখা) ===
        elif has_stat and not has_geo:
            ax.plot([0, 0, 4.2], [3.2, 0, 0], color="#111827", lw=1.4)
            if "অজিভ" in combined or "ক্রমযোজিত" in combined:
                xs = [0.5, 1.2, 1.9, 2.6, 3.3, 3.9]
                ys = [0.3, 0.8, 1.6, 2.4, 2.85, 3.0]
                ax.plot(xs, ys, "o-", color="#1E3A8A", lw=1.6, markersize=3.5)
                ax.text(2.1, 2.8, "Ogive Curve", fontsize=7.5, fontweight="bold", color="#1E3A8A")
            else:
                bars_x = [0.4, 1.1, 1.8, 2.5, 3.2]
                bars_h = [1.0, 1.8, 2.7, 2.1, 1.2]
                for bx, bh in zip(bars_x, bars_h):
                    ax.add_patch(patches.Rectangle((bx, 0), 0.7, bh, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.2))
                mids = [bx + 0.35 for bx in bars_x]
                ax.plot(mids, bars_h, "ro-", lw=1.3, markersize=3)
            ax.text(-0.25, 3.1, "f", fontsize=8.5, fontweight="bold")
            ax.text(-0.25, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.25, -0.08, "X", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.5, 4.6)
            ax.set_ylim(-0.5, 3.5)

        # === ৪. অর্থনীতির রেখাচিত্র (চাহিদা, জোগান, ভারসাম্য, উপযোগ, PPC) ===
        elif has_econ and not has_geo:
            has_demand = ("চাহিদা" in combined) or ("DD" in combined) or ("D'" in combined)
            has_supply = ("জোগান" in combined) or ("যোগান" in combined) or ("SS" in combined) or ("S'" in combined)
            has_ppc = ("উৎপাদন সম্ভাবনা" in combined) or ("PPC" in combined)
            has_utility = ("উপযোগ" in combined) or ("TU" in combined) or ("MU" in combined)

            ax.plot([0, 0, 4.2], [3.6, 0, 0], color="#111827", lw=1.4)
            ax.text(-0.22, 3.55, "Y", fontsize=8.5, fontweight="bold")
            ax.text(-0.28, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.25, -0.08, "X", fontsize=8.5, fontweight="bold")

            if has_ppc:
                t = np.linspace(0, np.pi / 2, 100)
                ax.plot(3.4 * np.cos(t), 3.0 * np.sin(t), color="#1E3A8A", lw=1.7)
                ax.text(-0.2, 3.0, "A", fontsize=8, fontweight="bold")
                ax.text(3.4, -0.32, "B", fontsize=8, fontweight="bold")
                ax.text(2.1, 2.2, "PPC", fontsize=8, fontweight="bold", color="#1E3A8A")
            elif has_utility and not has_demand and not has_supply:
                x = np.linspace(0.2, 3.6, 100)
                tu = 2.8 * np.sin(x * np.pi / 4.2)
                ax.plot(x, tu, color="#1E3A8A", lw=1.6)
                ax.plot([0.3, 3.7], [2.7, 0.2], color="#DC2626", ls="--", lw=1.4)
                ax.text(2.1, 2.9, "TU", fontsize=8, fontweight="bold", color="#1E3A8A")
                ax.text(3.55, 0.45, "MU", fontsize=8, fontweight="bold", color="#DC2626")
            elif has_demand and has_supply:
                ax.plot([0.7, 3.3], [3.0, 0.6], color="#1E3A8A", lw=1.6)
                ax.plot([0.7, 3.3], [0.6, 3.0], color="#DC2626", lw=1.6)
                ax.plot([0, 2.0], [1.8, 1.8], color="#374151", ls=":", lw=1.1)
                ax.plot([2.0, 2.0], [0, 1.8], color="#374151", ls=":", lw=1.1)
                ax.plot(2.0, 1.8, "ko", markersize=3.5)
                ax.text(0.45, 3.05, "D", fontsize=8, fontweight="bold", color="#1E3A8A")
                ax.text(3.38, 0.48, "D'", fontsize=8, fontweight="bold", color="#1E3A8A")
                ax.text(0.42, 0.48, "S", fontsize=8, fontweight="bold", color="#DC2626")
                ax.text(3.38, 3.05, "S'", fontsize=8, fontweight="bold", color="#DC2626")
                ax.text(2.18, 1.75, "E", fontsize=8.5, fontweight="bold")
                ax.text(-0.32, 1.75, "P", fontsize=8, fontweight="bold")
                ax.text(1.92, -0.32, "Q", fontsize=8, fontweight="bold")
            elif has_supply:
                ax.plot([0.6, 3.4], [0.6, 3.0], color="#DC2626", lw=1.7)
                ax.text(0.4, 0.45, "S", fontsize=8, fontweight="bold", color="#DC2626")
                ax.text(3.48, 3.0, "S'", fontsize=8, fontweight="bold", color="#DC2626")
            else:
                ax.plot([0.6, 3.4], [3.0, 0.6], color="#1E3A8A", lw=1.7)
                ax.text(0.4, 3.05, "D", fontsize=8, fontweight="bold", color="#1E3A8A")
                ax.text(3.48, 0.48, "D'", fontsize=8, fontweight="bold", color="#1E3A8A")

            ax.set_xlim(-0.55, 4.65)
            ax.set_ylim(-0.55, 4.0)

        # === ৫. জ্যামিতি ও পরিমিতির চিত্র ===
        elif "সমকোণী" in combined or ("ত্রিভুজ" in combined and "সমবাহু" not in combined):
            b_val = nums[0] if len(nums) >= 1 else "6"
            h_val = nums[1] if len(nums) >= 2 else "8"
            ax.plot([0, 4, 0, 0], [0, 0, 3, 0], color="#1E3A8A", lw=1.6)
            ax.fill([0, 4, 0], [0, 0, 3], color="#DBEAFE", alpha=0.55)
            ax.plot([0, 0.35, 0.35], [0.35, 0.35, 0], color="#1E3A8A", lw=1.0)
            ax.text(2.0, -0.45, f"Base = {b_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.text(-0.25, 1.5, f"h = {h_val} cm", ha="right", va="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-1.5, 4.6)
            ax.set_ylim(-0.8, 3.5)

        elif "সমবাহু" in combined:
            a_val = nums[0] if len(nums) >= 1 else "4"
            h_tri = 2 * math.sqrt(3)
            ax.plot([0, 4, 2, 0], [0, 0, h_tri, 0], color="#1E3A8A", lw=1.6)
            ax.fill([0, 4, 2], [0, 0, h_tri], color="#DBEAFE", alpha=0.55)
            ax.text(2.0, -0.45, f"a = {a_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-0.6, 4.6)
            ax.set_ylim(-0.8, h_tri + 0.5)

        elif "বৃত্তকলা" in combined:
            ang = nums[0] if len(nums) >= 1 else "60"
            r_val = nums[1] if len(nums) >= 2 else "6"
            ang_f = float(ang) if float(ang) <= 360 else 60.0
            wedge = patches.Wedge((0, 0), 1.0, 0, ang_f, facecolor="#FBCFE8", edgecolor="#9D174D", lw=1.5)
            ax.add_patch(wedge)
            ax.text(0.5, -0.18, f"r = {r_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.text(0.32, 0.16, f"{ang}°", fontsize=8, fontweight="bold")
            ax.set_xlim(-0.2, 1.25)
            ax.set_ylim(-0.35, 1.15)

        elif "বৃত্ত" in combined:
            r_val = nums[0] if len(nums) >= 1 else "7"
            circ = patches.Circle((0, 0), 1.0, facecolor="#FEF3C7", edgecolor="#1E3A8A", lw=1.5)
            ax.add_patch(circ)
            ax.plot([0, 1.0], [0, 0], color="#DC2626", lw=1.4)
            ax.plot(0, 0, "ko", markersize=3)
            ax.text(-0.14, -0.14, "O", fontsize=8, fontweight="bold")
            ax.text(0.5, 0.1, f"r = {r_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-1.25, 1.25)
            ax.set_ylim(-1.25, 1.25)

        elif "আয়ত" in combined or "আয়ত" in combined:
            if len(nums) >= 2:
                l_val, w_val = nums[0], nums[1]
            elif "13" in opt_nums:
                l_val, w_val = "12", "5"
            else:
                l_val, w_val = "10", "4"
            rect = patches.Rectangle((0, 0), 4.0, 2.2, facecolor="#FDE68A", edgecolor="#92400E", lw=1.5)
            ax.add_patch(rect)
            ax.plot([0, 4.0], [0, 2.2], color="#DC2626", ls="--", lw=1.2)
            ax.text(2.0, -0.4, f"Length = {l_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.text(4.15, 1.1, f"W = {w_val} cm", va="center", fontsize=8, fontweight="bold")
            ax.text(1.9, 1.25, "d", color="#DC2626", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.4, 5.4)
            ax.set_ylim(-0.7, 2.6)

        elif "সামান্তরিক" in combined:
            b_val = nums[1] if len(nums) >= 2 else (nums[0] if nums else "6")
            ax.plot([0, 4, 4.8, 0.8, 0], [0, 0, 2.2, 2.2, 0], color="#1E3A8A", lw=1.5)
            ax.fill([0, 4, 4.8, 0.8], [0, 0, 2.2, 2.2], color="#E0E7FF", alpha=0.55)
            ax.plot([0.8, 0.8], [0, 2.2], color="#DC2626", ls="--", lw=1.2)
            ax.text(2.2, -0.4, f"Base = {b_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.text(0.95, 1.1, "h = ?", color="#DC2626", va="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-0.4, 5.2)
            ax.set_ylim(-0.7, 2.6)

        elif "সিলিন্ডার" in combined or "বেলন" in combined:
            r_val = nums[0] if len(nums) >= 1 else "3"
            h_val = nums[1] if len(nums) >= 2 else "7"
            top_e = patches.Ellipse((0, 2.4), 2.0, 0.55, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4)
            bot_e = patches.Ellipse((0, 0), 2.0, 0.55, facecolor="#BFDBFE", edgecolor="#1E3A8A", lw=1.4)
            ax.add_patch(bot_e)
            ax.plot([-1.0, -1.0], [0, 2.4], color="#1E3A8A", lw=1.4)
            ax.plot([1.0, 1.0], [0, 2.4], color="#1E3A8A", lw=1.4)
            ax.add_patch(top_e)
            ax.plot([0, 1.0], [2.4, 2.4], color="#DC2626", lw=1.2)
            ax.text(0.5, 2.52, f"r={r_val}cm", ha="center", fontsize=7.5, fontweight="bold")
            ax.text(1.15, 1.2, f"h={h_val}cm", va="center", fontsize=7.5, fontweight="bold")
            ax.set_xlim(-1.4, 2.1)
            ax.set_ylim(-0.5, 3.0)

        elif "কোণক" in combined:
            r_val = nums[0] if len(nums) >= 1 else "3"
            h_val = nums[1] if len(nums) >= 2 else "4"
            base_e = patches.Ellipse((0, 0), 2.0, 0.5, facecolor="#FCE7F3", edgecolor="#9D174D", lw=1.4)
            ax.add_patch(base_e)
            ax.plot([-1.0, 0, 1.0], [0, 2.5, 0], color="#9D174D", lw=1.5)
            ax.plot([0, 0], [0, 2.5], color="#DC2626", ls="--", lw=1.1)
            ax.plot([0, 1.0], [0, 0], color="#1E3A8A", lw=1.1)
            ax.text(0.5, -0.35, f"r={r_val}", ha="center", fontsize=7.5, fontweight="bold")
            ax.text(-0.15, 1.2, f"h={h_val}", ha="right", fontsize=7.5, fontweight="bold")
            ax.set_xlim(-1.4, 1.5)
            ax.set_ylim(-0.55, 2.8)

        elif "রম্বস" in combined:
            d1_val = nums[0] if len(nums) >= 1 else "6"
            d2_val = nums[1] if len(nums) >= 2 else "8"
            ax.plot([0, 2.0, 0, -2.0, 0], [1.3, 0, -1.3, 0, 1.3], color="#1E3A8A", lw=1.6)
            ax.fill([0, 2.0, 0, -2.0], [1.3, 0, -1.3, 0], color="#E0E7FF", alpha=0.55)
            ax.plot([-2.0, 2.0], [0, 0], color="#DC2626", ls="--", lw=1.1)
            ax.plot([0, 0], [-1.3, 1.3], color="#DC2626", ls="--", lw=1.1)
            ax.text(0, -1.65, f"d1={d1_val}, d2={d2_val}", ha="center", fontsize=7.5, fontweight="bold")
            ax.set_xlim(-2.4, 2.4)
            ax.set_ylim(-1.9, 1.6)

        else:
            if not (has_geo or has_econ or has_phys or has_chem or has_stat):
                plt.close("all")
                return False
            s_val = nums[0] if len(nums) >= 1 else "5"
            sq = patches.Rectangle((0, 0), 2.2, 2.2, facecolor="#DCFCE7", edgecolor="#166534", lw=1.5)
            ax.add_patch(sq)
            ax.text(1.1, -0.35, f"a = {s_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-0.5, 2.8)
            ax.set_ylim(-0.6, 2.6)

        ax.set_aspect("equal")
        ax.axis("off")
        plt.tight_layout(pad=0.15)
        plt.savefig(out_png, bbox_inches="tight", dpi=180)
        plt.close("all")
        return os.path.exists(out_png)
    except Exception:
        plt.close("all")
        return False


def _render_inline_diagram(matplotlib_code: str, out_png: str) -> bool:
    """প্রশ্নের উদ্দীপকের চিত্র matplotlib দিয়ে এঁকে PNG ফাইল তৈরি করে।"""
    plt.close("all")
    fig, ax = plt.subplots(figsize=(2.4, 2.0), dpi=180)
    try:
        import numpy as np
        import matplotlib.patches as patches
    except Exception:
        np = None
        patches = None
    safe_globals = {
        "plt": plt,
        "math": math,
        "np": np,
        "patches": patches,
        "__builtins__": __builtins__,
    }
    clean_code = _sanitize_matplotlib_code(matplotlib_code)
    try:
        exec(clean_code, safe_globals, {"fig": fig, "ax": ax})
        plt.tight_layout(pad=0.2)
        plt.savefig(out_png, bbox_inches="tight", dpi=180)
        plt.close("all")
        return os.path.exists(out_png)
    except Exception:
        plt.close("all")
        return False


def _clean_single_option_value(val) -> str:
    """যেকোনো dict বা str অপশন থেকে কেবল আসল টেক্সট বের করে আনে।"""
    if val is None:
        return ""
    if isinstance(val, dict):
        for k in ("text", "value", "content", "option_text", "label", "name", "ans"):
            if val.get(k) is not None and str(val.get(k)).strip():
                txt = str(val.get(k)).strip()
                break
        else:
            parts = [
                str(v).strip()
                for k, v in val.items()
                if str(k).lower() not in ("code", "key", "id", "index", "letter")
                and v is not None
                and str(v).strip()
            ]
            txt = " ".join(parts)
    else:
        txt = str(val).strip()

    txt = re.sub(r"^[\(\[]?[কখগঘABCDabcd][\)\]\.:]\s*", "", txt).strip()
    return _fix_bangla_glitches(txt)


def _roman_fix_fields(opt_vals: list, romans: list):
    """বহুপদী প্রশ্নে ১/২/৩ কে i/ii/iii-তে রূপান্তর করে (অপশন ও বিবৃতি উভয়ে)।"""
    to_roman = {"১": "i", "২": "ii", "৩": "iii", "1": "i", "2": "ii", "3": "iii"}

    def _opt(v):
        t = (v or "").strip()
        if t and re.fullmatch(r"[\s,ও()১২৩123]+", t) and re.search(r"[১২৩123]", t) and re.search(r"[,ও]", t):
            t = re.sub(r"[১২৩123]", lambda m: to_roman[m.group()], t)
            t = t.replace("(", "").replace(")", "")
            t = re.sub(r"\s+", " ", t).strip()
        return t

    new_opts = [_opt(v) for v in opt_vals]

    marker = re.compile(r"^\(?\s*(i{1,3}|iv|[১২৩123])\s*\)?\s*[\.\)\-:।]?\s*", re.IGNORECASE)
    fixed, has_marker = [], 0
    for ln in romans or []:
        s = str(ln).strip()
        m = marker.match(s)
        if m and (m.group(1).lower().startswith("i") or m.group(1) in to_roman):
            has_marker += 1
            token = m.group(1)
            rn = to_roman.get(token, token.lower())
            s = f"{rn}. " + s[m.end():].strip()
        fixed.append(s)
    if fixed and has_marker == 0 and 2 <= len(fixed) <= 3:
        fixed = [f"{['i', 'ii', 'iii'][i]}. {s}" for i, s in enumerate(fixed)]
    return new_opts, fixed


def _normalize_question_dict(q: dict, fallback_idx: int) -> dict:
    """Gemini যেকোনো কী-নামে ডেটা পাঠালেও সেটিকে একক প্রমিত ফরম্যাটে রূপান্তর করে।"""
    if not isinstance(q, dict):
        return {
            "q_no": to_bn_num(fallback_idx),
            "question_text": _fix_bangla_glitches(str(q).strip()),
            "options": ["", "", "", ""],
            "correct_option": "",
            "explanation": "",
        }

    raw_qno = q.get("q_no") or q.get("number") or q.get("serial") or to_bn_num(fallback_idx)
    q_no = str(raw_qno).strip().rstrip(".")

    q_text = ""
    for q_key in ("question_text", "question", "stem", "q_text", "text", "title", "prompt", "প্রশ্ন"):
        cand = q.get(q_key)
        if cand is not None and str(cand).strip():
            q_text = str(cand).strip()
            break
    q_text = _fix_bangla_glitches(re.sub(r"^[০-৯0-9]+[\.\)]\s*", "", q_text).strip())

    stim_title = _fix_bangla_glitches(str(q.get("stimulus_title") or q.get("context_title") or "").strip())
    stim_text = _fix_bangla_glitches(str(q.get("stimulus_text") or q.get("stimulus") or q.get("passage") or q.get("context") or "").strip())
    stim_table = q.get("stimulus_table") or q.get("table")
    stim_diag_code = str(q.get("stimulus_diagram_code") or q.get("diagram_code") or q.get("figure_code") or q.get("plot_code") or q.get("matplotlib_code") or "").strip()

    romans = q.get("roman_statements") or q.get("statements") or []
    if isinstance(romans, str):
        romans = [_fix_bangla_glitches(ln.strip()) for ln in romans.splitlines() if ln.strip()]
    elif isinstance(romans, list):
        romans = [_fix_bangla_glitches(str(ln).strip()) for ln in romans if str(ln).strip()]
    roman_prompt = _fix_bangla_glitches(str(q.get("roman_prompt") or "").strip())

    raw_opts = q.get("options") or q.get("choices") or q.get("opts")
    opt_labels_bn = ["ক", "খ", "গ", "ঘ"]
    opt_labels_en = ["A", "B", "C", "D"]
    opt_vals = ["", "", "", ""]

    if isinstance(raw_opts, list):
        for i in range(min(4, len(raw_opts))):
            opt_vals[i] = _clean_single_option_value(raw_opts[i])
    elif isinstance(raw_opts, dict):
        for i in range(4):
            lbl_bn = opt_labels_bn[i]
            lbl_en = opt_labels_en[i]
            found = None
            for k_try in (lbl_bn, lbl_en, lbl_en.lower(), str(i + 1), f"option_{lbl_en.lower()}"):
                if k_try in raw_opts and raw_opts[k_try] is not None:
                    found = raw_opts[k_try]
                    break
            opt_vals[i] = _clean_single_option_value(found)
    else:
        for i in range(4):
            lbl_bn = opt_labels_bn[i]
            lbl_en = opt_labels_en[i]
            found = None
            for k_try in (
                f"option_{lbl_en.lower()}",
                f"opt_{lbl_en.lower()}",
                lbl_bn,
                f"option_{i + 1}",
            ):
                if k_try in q and q[k_try] is not None:
                    found = q[k_try]
                    break
            opt_vals[i] = _clean_single_option_value(found)

    opt_vals, romans = _roman_fix_fields(opt_vals, romans)

    raw_corr = q.get("correct_option") or q.get("answer") or q.get("correct") or ""
    if isinstance(raw_corr, dict):
        raw_corr = raw_corr.get("code") or raw_corr.get("answer") or raw_corr.get("text") or ""
    corr_str = str(raw_corr).strip().strip("().")
    en_to_bn_opt = {"A": "ক", "a": "ক", "B": "খ", "b": "খ", "C": "গ", "c": "গ", "D": "ঘ", "d": "ঘ", "1": "ক", "2": "খ", "3": "গ", "4": "ঘ"}
    corr_bn = en_to_bn_opt.get(corr_str, corr_str)
    if corr_bn not in ("ক", "খ", "গ", "ঘ"):
        corr_bn = "ক"

    expl = _fix_bangla_glitches(str(q.get("explanation") or q.get("explain") or "").strip())

    return {
        "q_no": q_no,
        "stimulus_title": stim_title,
        "stimulus_text": stim_text,
        "stimulus_table": stim_table,
        "stimulus_diagram_code": stim_diag_code,
        "question_text": q_text,
        "roman_statements": romans,
        "roman_prompt": roman_prompt,
        "options": opt_vals,
        "correct_option": corr_bn,
        "explanation": expl,
    }


def _render_board_docx_from_state(clean_name: str, state: dict) -> int:
    """সঞ্চিত সব প্রশ্ন থেকে সম্পূর্ণ Word (.docx) প্রশ্নপত্র রেন্ডার করে।"""
    school_name = _fix_bangla_glitches(state["school_name"])
    subject_name = _fix_bangla_glitches(state["subject_name"])
    subject_code = state["subject_code"]
    duration = _fix_bangla_glitches(state["duration"])
    full_marks = state["full_marks"]
    num_cols = state["columns"]
    include_omr_footer = state["include_omr_footer"]
    include_answer_key = state["include_answer_key"]
    q_list = state["questions"]

    page_w_in = 8.5
    margin_in = 0.42 if num_cols > 1 else 0.45
    usable_w_in = page_w_in - (2.0 * margin_in)
    col_gap_in = (200.0 / 1440.0) if num_cols > 1 else 0.0
    single_col_w_in = (usable_w_in - ((num_cols - 1) * col_gap_in)) / max(1, num_cols)

    if num_cols == 1:
        body_pt = 11.0
        half_opt_w = Inches(single_col_w_in / 2.0)
        stim_tbl_total_w = single_col_w_in
        img_w = Inches(2.6)
    elif num_cols == 2:
        body_pt = 10.5
        half_opt_w = Inches(single_col_w_in / 2.0)
        stim_tbl_total_w = single_col_w_in
        img_w = Inches(2.05)
    else:
        body_pt = 9.5
        half_opt_w = Inches(single_col_w_in / 2.0)
        stim_tbl_total_w = single_col_w_in
        img_w = Inches(1.6)

    doc = Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Kalpurush"
    normal_style.font.size = Pt(body_pt)
    normal_style.paragraph_format.line_spacing = 1.0
    normal_style.paragraph_format.space_before = Pt(0)
    normal_style.paragraph_format.space_after = Pt(2.0 if num_cols == 1 else 1.5)

    sec0 = doc.sections[0]
    _configure_compact_margins(sec0, margin_in=0.45 if num_cols == 1 else 0.42)
    _set_section_columns(sec0, num_cols=1, sep=False)

    # --- ১. শীর্ষ পরীক্ষার শিরোনাম ব্লক ---
    hdr_tbl = doc.add_table(rows=2, cols=3)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_borderless(hdr_tbl)
    col_widths = [Inches(2.1), Inches(3.4), Inches(2.1)]
    for row in hdr_tbl.rows:
        for idx, w in enumerate(col_widths):
            row.cells[idx].width = w

    p_time = hdr_tbl.cell(0, 0).paragraphs[0]
    p_time.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _add_styled_run(p_time, f"সময়—{duration}", size_pt=10, bold=True)

    p_school = hdr_tbl.cell(0, 1).paragraphs[0]
    p_school.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_styled_run(p_school, school_name.strip(), size_pt=14, bold=True)

    p_code = hdr_tbl.cell(0, 2).paragraphs[0]
    p_code.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    code_digits = " | ".join(list(re.sub(r"\s+", "", subject_code)))
    _add_styled_run(p_code, f"বিষয় কোড : [{code_digits}]", size_pt=10, bold=True)

    p_subj = hdr_tbl.cell(1, 1).paragraphs[0]
    p_subj.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_styled_run(p_subj, subject_name.strip(), size_pt=11, bold=True)

    p_marks = hdr_tbl.cell(1, 2).paragraphs[0]
    p_marks.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _add_styled_run(p_marks, f"পূর্ণমান—{full_marks}", size_pt=10, bold=True)

    # বিশেষ দ্রষ্টব্য বক্স
    notice_tbl = doc.add_table(rows=1, cols=1)
    notice_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    ncell = notice_tbl.cell(0, 0)
    ncell.width = Inches(7.6)
    _set_cell_borders(ncell, color="222222", sz="6")
    _set_cell_shading(ncell, "F8FAFC")
    np = ncell.paragraphs[0]
    np.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    np.paragraph_format.line_spacing = 1.0
    _add_styled_run(np, "বিশেষ দ্রষ্টব্য : ", size_pt=8.5, bold=True)
    _add_styled_run(
        np,
        "সরবরাহকৃত বহুনির্বাচনি অভীক্ষার উত্তরপত্রে প্রশ্নের ক্রমিক নম্বরের বিপরীতে প্রদত্ত "
        "বর্ণসংবলিত বৃত্তসমূহ হতে সঠিক/সর্বোৎকৃষ্ট উত্তরের বৃত্তটি বল পয়েন্ট কলম দ্বারা সম্পূর্ণ ভরাট কর। "
        "প্রতিটি প্রশ্নের মান ১। সকল প্রশ্নের উত্তর দিতে হবে। প্রশ্নপত্রে কোনো প্রকার দাগ/চিহ্ন দেওয়া যাবে না।",
        size_pt=8.5,
    )

    # --- ২. মূল প্রশ্নপত্র সেকশন (১, ২ বা ৩ কলাম) ---
    if num_cols > 1:
        q_sec = doc.add_section(WD_SECTION.CONTINUOUS)
        _configure_compact_margins(q_sec, margin_in=0.42)
        _set_section_columns(q_sec, num_cols=num_cols, sep=True, space_twips=200)
    else:
        p_sp = doc.add_paragraph()
        p_sp.paragraph_format.space_before = Pt(4)

    temp_diagrams = []
    answer_records = []

    for idx, q in enumerate(q_list, start=1):
        q_no = to_bn_num(idx)
        stim_title = q.get("stimulus_title", "")
        stim_text = q.get("stimulus_text", "")
        stim_table = q.get("stimulus_table")
        stim_diag_code = q.get("stimulus_diagram_code", "")
        q_text = q.get("question_text", "")
        romans = q.get("roman_statements") or []
        roman_prompt = q.get("roman_prompt", "")
        opt_vals = q.get("options") or ["", "", "", ""]
        corr = q.get("correct_option", "")
        expl = q.get("explanation", "")

        answer_records.append((q_no, corr, expl))

        if stim_title:
            pst = doc.add_paragraph()
            pst.paragraph_format.space_before = Pt(4 if num_cols == 1 else 3)
            pst.paragraph_format.keep_with_next = True
            _add_styled_run(pst, f"■ {stim_title}", size_pt=body_pt, bold=True)

        if stim_text:
            pstx = doc.add_paragraph()
            pstx.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pstx.paragraph_format.keep_with_next = True
            _add_styled_run(pstx, stim_text, size_pt=body_pt)

        # যদি stimulus_text-এর ভেতরে Markdown পাইপ টেবিল (| col1 | col2 |) থাকে, তবে সেটিকেও নেটিভ Word টেবিলে রূপান্তর করা
        if (not stim_table) and stim_text and "|" in stim_text:
            txt_lines = [ln.strip() for ln in stim_text.splitlines() if ln.strip()]
            tbl_lines = [ln for ln in txt_lines if ln.count("|") >= 2]
            non_tbl_lines = [ln for ln in txt_lines if ln.count("|") < 2]
            if len(tbl_lines) >= 2:
                parsed_rows = []
                for tln in tbl_lines:
                    if re.match(r"^[\|\s\-:]+$", tln):
                        continue
                    cells = [c.strip() for c in tln.strip("|").split("|")]
                    if any(cells):
                        parsed_rows.append(cells)
                if len(parsed_rows) >= 2:
                    stim_table = parsed_rows
                    stim_text = " ".join(non_tbl_lines).strip()

        if isinstance(stim_table, list) and stim_table and isinstance(stim_table[0], list):
            r_cnt = len(stim_table)
            c_cnt = max(len(r) for r in stim_table)
            st_tbl = doc.add_table(rows=r_cnt, cols=c_cnt)
            st_tbl.autofit = False
            st_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            col_w = Inches(stim_tbl_total_w / max(1, c_cnt))
            for r_i, row_vals in enumerate(stim_table):
                for c_i in range(c_cnt):
                    cell = st_tbl.cell(r_i, c_i)
                    cell.width = col_w
                    _set_cell_borders(cell, color="333333", sz="4")
                    if r_i == 0:
                        _set_cell_shading(cell, "EEF2F6")
                    cp = cell.paragraphs[0]
                    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if r_i == 0 else WD_ALIGN_PARAGRAPH.LEFT
                    cp.paragraph_format.line_spacing = 1.0
                    val_str = str(row_vals[c_i]) if c_i < len(row_vals) else ""
                    _add_styled_run(cp, val_str, size_pt=body_pt - 0.5, bold=(r_i == 0))

        diag_file = f"_exam_diag_{int(time.time() * 1000)}_{idx}.png"
        has_diag = False
        if stim_diag_code:
            has_diag = _render_inline_diagram(stim_diag_code, diag_file)
        if not has_diag:
            has_diag = _auto_generate_geometry_diagram(q, diag_file, q_index=idx)
        if has_diag and os.path.exists(diag_file):
            temp_diagrams.append(diag_file)
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.keep_with_next = True
            p_img.add_run().add_picture(diag_file, width=img_w)
            if "চিত্র" not in q_text and not stim_text and not stim_title and len(q_text) > 1:
                q_text = f"নিচের চিত্রে প্রদর্শিত তথ্য অনুযায়ী, {q_text[0].lower() + q_text[1:]}"

        pq = doc.add_paragraph()
        pq.paragraph_format.space_before = Pt(3 if num_cols == 1 else 2)
        pq.paragraph_format.keep_with_next = True
        _add_styled_run(pq, f"{q_no}. ", size_pt=body_pt, bold=True)
        _add_styled_run(pq, q_text, size_pt=body_pt, bold=bool(romans))

        if isinstance(romans, list) and romans:
            for r_line in romans:
                pr = doc.add_paragraph()
                pr.paragraph_format.left_indent = Inches(0.22 if num_cols == 1 else 0.16)
                pr.paragraph_format.keep_with_next = True
                _add_styled_run(pr, str(r_line).strip(), size_pt=body_pt)
            pr_ask = doc.add_paragraph()
            pr_ask.paragraph_format.keep_with_next = True
            _add_styled_run(
                pr_ask,
                roman_prompt or "নিচের কোনটি সঠিক?",
                size_pt=body_pt,
                bold=True,
            )

        opt_labels = ["ক", "খ", "গ", "ঘ"]
        opt_tbl = doc.add_table(rows=2, cols=2)
        opt_tbl.autofit = False
        _set_table_borderless(opt_tbl)
        grid_map = [(0, 0, 0), (0, 1, 1), (1, 0, 2), (1, 1, 3)]
        for r_i, c_i, o_idx in grid_map:
            cell = opt_tbl.cell(r_i, c_i)
            cell.width = half_opt_w
            op = cell.paragraphs[0]
            op.paragraph_format.line_spacing = 1.0
            op.paragraph_format.space_before = Pt(0)
            op.paragraph_format.space_after = Pt(1.5 if num_cols == 1 else 1.0)
            _add_styled_run(op, f"({opt_labels[o_idx]}) ", size_pt=body_pt, bold=True)
            val_txt = opt_vals[o_idx] if o_idx < len(opt_vals) else ""
            _add_styled_run(op, val_txt, size_pt=body_pt)

    # --- ৩. নিচের OMR বৃত্ত সারি ---
    if include_omr_footer:
        if num_cols > 1:
            omr_sec = doc.add_section(WD_SECTION.CONTINUOUS)
            _configure_compact_margins(omr_sec, margin_in=0.42)
            _set_section_columns(omr_sec, num_cols=1, sep=False)
        else:
            p_omr_sp = doc.add_paragraph()
            p_omr_sp.paragraph_format.space_before = Pt(6)

        omr_cols = 10
        omr_rows = math.ceil(len(q_list) / omr_cols)
        omr_tbl = doc.add_table(rows=omr_rows, cols=omr_cols)
        omr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell_w = Inches(7.6 / omr_cols)
        for r_i in range(omr_rows):
            for c_i in range(omr_cols):
                q_idx = r_i * omr_cols + c_i
                cell = omr_tbl.cell(r_i, c_i)
                cell.width = cell_w
                _set_cell_borders(cell, color="444444", sz="4")
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.line_spacing = 1.0
                if q_idx < len(q_list):
                    bn_i = to_bn_num(q_idx + 1)
                    _add_styled_run(p, f"{bn_i} ", size_pt=7.2, bold=True)
                    _add_styled_run(p, "ক খ গ ঘ", size_pt=6.8)

    # --- ৪. উত্তরমালা (Answer Key) ---
    if include_answer_key and answer_records:
        ans_sec = doc.add_section(WD_SECTION.NEW_PAGE)
        _configure_compact_margins(ans_sec, margin_in=0.5)
        _set_section_columns(ans_sec, num_cols=1, sep=False)

        pa_hdr = doc.add_paragraph()
        pa_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        _add_styled_run(pa_hdr, f"উত্তরমালা — {school_name} ({subject_name})", size_pt=12, bold=True)

        ans_cols = 5
        ans_rows = math.ceil(len(answer_records) / ans_cols)
        ans_tbl = doc.add_table(rows=ans_rows, cols=ans_cols)
        ans_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        aw = Inches(7.5 / ans_cols)
        for r_i in range(ans_rows):
            for c_i in range(ans_cols):
                idx = r_i * ans_cols + c_i
                cell = ans_tbl.cell(r_i, c_i)
                cell.width = aw
                _set_cell_borders(cell, color="888888", sz="4")
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if idx < len(answer_records):
                    qn_s, co_s, _ = answer_records[idx]
                    _add_styled_run(p, f"{qn_s}. ({co_s})", size_pt=9.5, bold=True)

    doc.save(clean_name)
    for tmp_f in temp_diagrams:
        if os.path.exists(tmp_f):
            os.remove(tmp_f)

    return len(q_list)


# --- এজেন্টের ২০টি কাস্টম টুল ---

def create_board_exam_paper(
    filename: str,
    school_name: str,
    subject_name: str,
    questions_json: str,
    subject_code: str = "১১০",
    duration: str = "৩০ মিনিট",
    full_marks: str = "৩০",
    columns: int = 3,
    include_omr_footer: bool = True,
    include_answer_key: bool = True,
    append_mode: bool = False,
) -> str:
    """বোর্ড ও স্কুলের টেস্ট পরীক্ষার ১-কলাম, ২-কলাম বা ৩-কলাম লেআউটে
    সাজানো Word (.docx) প্রশ্নপত্র তৈরি করে।
    ১০, ২০, ৩০, ৫০ বা ১০০+ প্রশ্নের ক্ষেত্রে বড় সেট হলে ২৫–৩০টি করে ব্যাচে
    প্রথমবার append_mode=False এবং পরের ব্যাচগুলোতে একই filename দিয়ে
    append_mode=True চালালে সব প্রশ্ন ধারাবাহিকভাবে একটি ফাইলে যুক্ত হবে।
    """
    clean_name = re.sub(r"[^\w\-_\. ]", "_", filename).strip()
    if not clean_name.endswith(".docx"):
        clean_name += ".docx"

    try:
        q_raw = json.loads(questions_json)
        if isinstance(q_raw, dict) and "questions" in q_raw:
            q_raw = q_raw["questions"]
        if not isinstance(q_raw, list) or not q_raw:
            return "questions_json অবশ্যই প্রশ্নের একটি অ-শূন্য JSON তালিকা হতে হবে।"
    except Exception as e:
        return (
            f"questions_json সঠিক JSON ফরম্যাটে নেই: {str(e)}। "
            "JSON স্ট্রিংয়ের ভেতরে LaTeX লিখলে ডাবল ব্যাকস্ল্যাশ (\\frac, \\sqrt) "
            "অথবা সরাসরি ইউনিকোড (π, √3, ×, 1/2) ব্যবহার করে আবার চালাও।"
        )

    try:
        col_val = int(columns)
    except Exception:
        col_val = 3
    num_cols = col_val if col_val in (1, 2, 3) else 3

    papers_store = st.session_state.setdefault("active_exam_papers", {})
    if append_mode and clean_name in papers_store:
        state = papers_store[clean_name]
    else:
        state = {
            "school_name": school_name.strip() or "StudyRoom Model School",
            "subject_name": subject_name.strip() or "বহুনির্বাচনি অভীক্ষা",
            "subject_code": subject_code.strip() or "১১০",
            "duration": duration.strip() or "৩০ মিনিট",
            "full_marks": full_marks.strip() or to_bn_num(len(q_raw)),
            "columns": num_cols,
            "include_omr_footer": bool(include_omr_footer),
            "include_answer_key": bool(include_answer_key),
            "questions": [],
        }
        papers_store[clean_name] = state

    start_idx = len(state["questions"]) + 1
    normalized_batch = []
    incomplete_qs = []
    for offset, item in enumerate(q_raw):
        q_serial = start_idx + offset
        norm_q = _normalize_question_dict(item, q_serial)
        opts_ok = all(bool(str(x).strip()) for x in norm_q["options"])
        if not norm_q["question_text"] or not opts_ok:
            incomplete_qs.append(to_bn_num(q_serial))
        normalized_batch.append(norm_q)

    missing_stim_qs = []
    missing_diag_qs = []
    for offset, norm_q in enumerate(normalized_batch):
        q_serial = start_idx + offset
        qt = norm_q["question_text"]
        stx = norm_q["stimulus_text"]
        has_stim = bool(stx or norm_q["stimulus_table"] or norm_q["stimulus_diagram_code"])
        if ("উদ্দীপক" in qt) and not has_stim and offset == 0:
            missing_stim_qs.append(to_bn_num(q_serial))
        if any(w in (qt + " " + stx) for w in ("তীরচিত্র", "ভেনচিত্র", "লেখচিত্র", "চিত্রে", "চিত্রটি")) and not norm_q["stimulus_diagram_code"]:
            missing_diag_qs.append(to_bn_num(q_serial))

    missing_roman_qs = []
    for offset, norm_q in enumerate(normalized_batch):
        q_serial = start_idx + offset
        opts_str = " ".join(str(x) for x in norm_q["options"])
        if re.search(r"\bi{1,3}\b\s*(?:ও|,)", opts_str) and len(norm_q["roman_statements"]) < 3:
            missing_roman_qs.append(to_bn_num(q_serial))

    if missing_roman_qs:
        r_list = ", ".join(missing_roman_qs[:6])
        return (
            f"ত্রুটি: বহুপদী প্রশ্ন নং ({r_list})-এ অপশন (i ও ii / i, ii ও iii) দেওয়া হলেও "
            "'roman_statements'-এ i, ii, iii তিনটি বিবৃতি দেওয়া হয়নি। "
            "প্রতিটি বহুপদী প্রশ্নে অবশ্যই 'roman_statements': ['i. ...', 'ii. ...', 'iii. ...'] দিয়ে আবার কল করো।"
        )

    if missing_diag_qs:
        d_list = ", ".join(missing_diag_qs[:6])
        return (
            f"ত্রুটি: প্রশ্ন নং ({d_list})-এ চিত্র/তীরচিত্র/ভেনচিত্র/লেখচিত্রের কথা উল্লেখ থাকলেও "
            "'stimulus_diagram_code'-এ Python matplotlib কোড দেওয়া হয়নি। "
            "প্রতিটি চিত্রযুক্ত প্রশ্নে অবশ্যই 'stimulus_diagram_code'-এ নির্ভুল matplotlib কোড দিয়ে আবার কল করো।"
        )

    if incomplete_qs or missing_stim_qs:
        err_parts = []
        if incomplete_qs:
            bad_list = ", ".join(incomplete_qs[:8])
            err_parts.append(
                f"প্রশ্ন নং ({bad_list})-এর মূল প্রশ্ন অথবা চারটি অপশন (ক, খ, গ, ঘ)-এর মধ্যে কোনো একটি ফাঁকা রয়েছে"
            )
        if missing_stim_qs:
            st_list = ", ".join(missing_stim_qs[:6])
            err_parts.append(
                f"প্রশ্ন নং ({st_list})-এ উদ্দীপকের কথা বলা হলেও 'stimulus_text' বা 'stimulus_table' দেওয়া হয়নি"
            )
        return (
            "ত্রুটি: " + " এবং ".join(err_parts) + "। "
            "প্রতিটি প্রশ্নে অবশ্যই পূর্ণাঙ্গ 'question_text', চারটি অ-ফাঁকা অপশন ('ক', 'খ', 'গ', 'ঘ') "
            "এবং উদ্দীপক থাকলে 'stimulus_text' দিয়ে আবার কল করো।"
        )

    state["questions"].extend(normalized_batch)
    if full_marks and str(full_marks).strip():
        state["full_marks"] = str(full_marks).strip()
    else:
        state["full_marks"] = to_bn_num(len(state["questions"]))

    diag_chapters_kw = ("সেট", "ফাংশন", "ভেক্টর", "জ্যামিতি", "ত্রিকোণমিতি", "স্থানাঙ্ক", "পরিমিতি", "বর্তনী", "তরঙ্গ", "আলোক", "গতি", "বল", "পরমাণু", "পরিসংখ্যান", "অর্থনীতি", "চাহিদা", "জোগান", "উপযোগ")
    _diag_subjects = ("গণিত", "পদার্থ", "অর্থনীতি", "পরিসংখ্যান", "জ্যামিতি", "ত্রিকোণমিতি", "Math", "Physics", "Economics")
    subj_and_qs = f"{subject_name} " + " ".join(x.get("question_text", "") for x in state["questions"][:10])
    diag_count = sum(1 for x in state["questions"] if str(x.get("stimulus_diagram_code") or "").strip())
    _needs_diagram = any(s in str(subject_name) for s in _diag_subjects) and any(k in subj_and_qs for k in diag_chapters_kw)
    if len(state["questions"]) >= 15 and _needs_diagram and diag_count < 4 and not st.session_state.get("_skip_diagram_check"):
        # Roll back this batch so Gemini adds at least 4 diagram questions and retries cleanly
        state["questions"] = state["questions"][: start_idx - 1]
        return (
            f"ত্রুটি: এই অধ্যায়ে চিত্র/লেখচিত্র থাকা সত্ত্বেও বর্তমানে মাত্র {to_bn_num(diag_count)}টি চিত্রযুক্ত প্রশ্ন দেওয়া হয়েছে। "
            "কমপক্ষে ৪টি প্রশ্নে (যেমন ভেনচিত্র, তীরচিত্র/Arrow Mapping ও ফাংশন লেখচিত্র) অবশ্যই "
            "'stimulus_diagram_code'-এ নির্ভুল Python matplotlib কোড দিয়ে আবার কল করো।"
        )

    total_now = _render_board_docx_from_state(clean_name, state)

    st.session_state["latest_docx"] = clean_name
    if "current_docx" in st.session_state and clean_name not in st.session_state.current_docx:
        st.session_state.current_docx.append(clean_name)

    action_word = "যুক্ত হয়ে মোট" if append_mode else "তৈরি হয়েছে ("
    log_tool(
        f"📄 বোর্ড মডেল টেস্ট পেপার টুল: '{clean_name}' ({to_bn_num(total_now)}টি প্রশ্ন, {to_bn_num(num_cols)} কলাম)"
    )
    return (
        f"'{clean_name}' ফাইলে {to_bn_num(len(normalized_batch))}টি প্রশ্ন {action_word} "
        f"{to_bn_num(total_now)}টি প্রশ্ন সম্পন্ন হয়েছে ({to_bn_num(num_cols)} কলাম, OMR ও উত্তরমালাসহ)।"
    )


# --- ব্যাচ OMR মূল্যায়ন (একসাথে ২০–৪০+ শিক্ষার্থীর OMR ও উত্তরপত্র যাচাই + Excel রেজাল্ট) ---

def _build_omr_result_excel(clean_name: str, exam_title: str, students_data: list[dict], neg_mark: float, mark_per_q: float) -> str:
    """২০–৪০+ শিক্ষার্থীর OMR মূল্যায়নের ফলাফল থেকে স্টাইলড Excel (.xlsx) রেজাল্ট শিট তৈরি করে।"""
    wb = openpyxl.Workbook()
    ws_sum = wb.active
    ws_sum.title = "Result_Sheet"

    header_font = Font(name="Kalpurush", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="9E2296", end_color="9E2296", fill_type="solid")
    sub_fill = PatternFill(start_color="F6EBFD", end_color="F6EBFD", fill_type="solid")
    body_font = Font(name="Kalpurush", size=11)
    bold_font = Font(name="Kalpurush", size=11, bold=True)
    zebra_fill = PatternFill(start_color="FAF7FC", end_color="FAF7FC", fill_type="solid")
    pass_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fail_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    thin_side = Side(border_style="thin", color="D8CCE2")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # শিরোনাম ব্যানার
    ws_sum.merge_cells("A1:J1")
    title_cell = ws_sum["A1"]
    title_cell.value = f"{exam_title} — OMR ফলাফল তালিকা (মোট পরীক্ষার্থী: {to_bn_num(len(students_data))} জন)"
    title_cell.font = Font(name="Kalpurush", size=13, bold=True, color="3B1740")
    title_cell.fill = sub_fill
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 28

    headers = [
        "মেধাক্রম",
        "রোল / আইডি",
        "পরীক্ষার্থীর নাম",
        "ফাইল / পৃষ্ঠা",
        "মোট প্রশ্ন",
        "সঠিক উত্তর",
        "ভুল উত্তর",
        "উত্তর দেয়নি",
        "নেগেটিভ কাটা",
        "প্রাপ্ত নম্বর",
    ]
    for c_idx, h_txt in enumerate(headers, start=1):
        c = ws_sum.cell(row=2, column=c_idx, value=h_txt)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = cell_border
    ws_sum.row_dimensions[2].height = 25
    ws_sum.freeze_panes = "A3"

    # প্রাপ্ত নম্বর অনুযায়ী মেধাক্রম সাজানো
    enriched = []
    for st_item in students_data:
        total_q = int(st_item.get("total_questions") or 0)
        correct = int(st_item.get("correct") or 0)
        wrong = int(st_item.get("wrong") or 0)
        unanswered = max(0, total_q - correct - wrong) if total_q else int(st_item.get("unanswered") or 0)
        deducted = round(wrong * float(neg_mark), 2)
        net_score = round((correct * float(mark_per_q)) - deducted, 2)
        enriched.append({
            **st_item,
            "total_q": total_q,
            "correct": correct,
            "wrong": wrong,
            "unanswered": unanswered,
            "deducted": deducted,
            "net_score": net_score,
        })

    enriched.sort(key=lambda x: x["net_score"], reverse=True)

    for rank_idx, item in enumerate(enriched, start=1):
        r_num = rank_idx + 2
        row_vals = [
            rank_idx,
            item.get("roll") or "-",
            item.get("student_name") or f"পরীক্ষার্থী {rank_idx}",
            item.get("source_ref") or "-",
            item["total_q"],
            item["correct"],
            item["wrong"],
            item["unanswered"],
            item["deducted"],
            item["net_score"],
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            c = ws_sum.cell(row=r_num, column=c_idx, value=val)
            c.font = bold_font if c_idx in (1, 10) else body_font
            c.alignment = Alignment(
                horizontal="left" if c_idx in (3, 4) else "center",
                vertical="center",
            )
            c.border = cell_border
            if r_num % 2 == 1:
                c.fill = zebra_fill
            if c_idx == 10:
                pass_thresh = (item["total_q"] * float(mark_per_q)) * 0.33 if item["total_q"] else 0
                c.fill = pass_fill if item["net_score"] >= pass_thresh else fail_fill

    col_widths = [10, 14, 26, 20, 12, 12, 12, 12, 14, 14]
    for idx, w in enumerate(col_widths, start=1):
        ws_sum.column_dimensions[get_column_letter(idx)].width = w

    # ২য় শিট: প্রশ্নভিত্তিক বিস্তারিত (Question-by-Question Log)
    ws_det = wb.create_sheet(title="Detailed_Answers")
    det_headers = ["রোল / আইডি", "পরীক্ষার্থীর নাম", "সঠিক উত্তরসমূহ / ভুল প্রশ্ন তালিকা", "মন্তব্য"]
    for c_idx, h_txt in enumerate(det_headers, start=1):
        c = ws_det.cell(row=1, column=c_idx, value=h_txt)
        c.font = header_font
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = cell_border
    ws_det.freeze_panes = "A2"

    for idx, item in enumerate(enriched, start=2):
        wrong_list = item.get("wrong_details") or ""
        if isinstance(wrong_list, list):
            wrong_list = ", ".join(str(x) for x in wrong_list)
        vals = [
            item.get("roll") or "-",
            item.get("student_name") or f"পরীক্ষার্থী {idx - 1}",
            wrong_list or "সবগুলো সঠিক বা বিবরণ সংযুক্ত",
            item.get("remarks") or "",
        ]
        for c_idx, val in enumerate(vals, start=1):
            c = ws_det.cell(row=idx, column=c_idx, value=val)
            c.font = body_font
            c.alignment = Alignment(vertical="top", wrap_text=True)
            c.border = cell_border

    for idx, w in enumerate([15, 25, 55, 25], start=1):
        ws_det.column_dimensions[get_column_letter(idx)].width = w

    wb.save(clean_name)
    return clean_name


def batch_evaluate_omr_sheets(
    exam_title: str = "মডেল টেস্ট OMR ফলাফল",
    answer_key_text: str = "",
    negative_mark_per_wrong: float = 0.0,
    marks_per_question: float = 1.0,
    excel_filename: str = "OMR_Batch_Result.xlsx",
) -> str:
    """একসাথে ২০–৪০+ জন শিক্ষার্থীর OMR খাতার ছবি (বা স্ক্যানড PDF পৃষ্ঠাসমূহ) এবং
    উত্তরপত্রের ছবি/টেক্সট মিলিয়ে সবার ফলাফল তৈরি করে এবং Excel (.xlsx) ফাইলে সেভ করে।
    """
    clean_xlsx = re.sub(r"[^\w\-_\. ]", "_", excel_filename).strip()
    if not clean_xlsx.endswith(".xlsx"):
        clean_xlsx += ".xlsx"

    docs = st.session_state.get("uploaded_docs_list", [])
    if not docs:
        return (
            "বর্তমানে কোনো OMR খাতার ছবি বা PDF আপলোড করা নেই। "
            "নিচের '+' বাটন থেকে উত্তরপত্র এবং ২০–৪০টি OMR ছবি (বা স্ক্যানড PDF) একসাথে আপলোড করুন।"
        )

    client = st.session_state.client

    # সব আপলোড করা ইমেজ ও স্ক্যানড PDF পৃষ্ঠাগুলোকে একক তালিকায় আনা
    sheet_items: list[dict] = []
    for d in docs:
        kind = d.get("kind")
        fname = d.get("name", "sheet")
        if kind == "image" and d.get("raw_bytes"):
            sheet_items.append({
                "label": fname,
                "bytes": d["raw_bytes"],
                "mime": d.get("mime_type") or "image/jpeg",
            })
        elif kind == "pdf" and d.get("raw_bytes"):
            reader = PdfReader(io.BytesIO(d["raw_bytes"]))
            for p_idx, page in enumerate(reader.pages, start=1):
                writer = PdfWriter()
                writer.add_page(page)
                buf = io.BytesIO()
                writer.write(buf)
                sheet_items.append({
                    "label": f"{fname} (পৃষ্ঠা {p_idx})",
                    "bytes": buf.getvalue(),
                    "mime": "application/pdf",
                })

    if not sheet_items:
        return "মূল্যায়নের জন্য কোনো ছবি বা PDF পৃষ্ঠা পাওয়া যায়নি।"

    # ধাপ ১: উত্তরপত্র (Answer Key) শনাক্ত ও এক্সট্র্যাক্ট করা
    resolved_answer_key = (answer_key_text or "").strip()
    omr_sheets_to_grade = list(sheet_items)

    if not resolved_answer_key and len(sheet_items) >= 2:
        # প্রথম বা শেষ ফাইলগুলোর মধ্যে কোনটি Answer Key তা Vision দিয়ে শনাক্ত করা
        probe_candidates = [sheet_items[0]]
        if len(sheet_items) > 1:
            probe_candidates.append(sheet_items[-1])

        for cand in probe_candidates:
            check_prompt = (
                "এই ছবি/পৃষ্ঠাটি কি কোনো পরীক্ষার 'উত্তরমালা / উত্তরপত্র (Answer Key)' "
                "(যেখানে ১. (ক), ২. (খ)... আকারে সঠিক উত্তর লেখা আছে), নাকি কোনো শিক্ষার্থীর "
                "বৃত্ত ভরাট করা OMR উত্তরপত্র? "
                "যদি এটি উত্তরমালা (Answer Key) হয়, তবে নিচের JSON ফরম্যাটে সব উত্তর দাও: "
                '{"is_answer_key": true, "answers": {"1": "ক", "2": "খ"}} '
                'আর যদি শিক্ষার্থীর OMR খাতা হয় তবে {"is_answer_key": false} রিটার্ন করো।'
            )
            try:
                part = types.Part.from_bytes(data=cand["bytes"], mime_type=cand["mime"])
                res = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=[part, check_prompt],
                    config=types.GenerateContentConfig(temperature=0.05),
                )
                jm = re.search(r"\{.*\}", res.text or "", re.DOTALL)
                if jm:
                    parsed_chk = json.loads(jm.group(0))
                    if parsed_chk.get("is_answer_key") and parsed_chk.get("answers"):
                        resolved_answer_key = json.dumps(parsed_chk["answers"], ensure_ascii=False)
                        omr_sheets_to_grade = [x for x in sheet_items if x["label"] != cand["label"]]
                        break
            except Exception:
                pass

    if not resolved_answer_key:
        return (
            "আপলোড করা ফাইলগুলোর মধ্যে আলাদা কোনো উত্তরমালা (Answer Key) শনাক্ত করা যায়নি। "
            "অনুগ্রহ করে উত্তরপত্রের একটি পরিষ্কার ছবি আপলোড করুন অথবা চ্যাটে সঠিক উত্তরগুলো "
            "(যেমন: ১-ক, ২-খ, ৩-গ...) লিখে দিন।"
        )

    if not omr_sheets_to_grade:
        return "শুধু উত্তরপত্র পাওয়া গেছে, শিক্ষার্থীর OMR খাতার ছবি পাওয়া যায়নি।"

    # ধাপ ২: ২০–৪০+ OMR খাতা ৫টি করে ব্যাচে প্রসেস করা (যাতে একটিও বাদ না পড়ে ও টোকেন না ভাঙে)
    all_student_results: list[dict] = []
    batch_size = 5
    total_sheets = len(omr_sheets_to_grade)

    for b_start in range(0, total_sheets, batch_size):
        batch = omr_sheets_to_grade[b_start : b_start + batch_size]
        parts = []
        batch_labels = []
        for idx_in_b, item in enumerate(batch, start=1):
            batch_labels.append(f"Image_{idx_in_b}: {item['label']}")
            parts.append(
                types.Part.from_bytes(data=item["bytes"], mime_type=item["mime"])
            )

        grade_prompt = (
            "তুমি একজন নির্ভুল OMR পরীক্ষক। নিচে দেওয়া সঠিক উত্তরমালা (Answer Key) অনুযায়ী "
            f"এই ব্যাচের {len(batch)}টি শিক্ষার্থীর OMR খাতা মূল্যায়ন করো।\n\n"
            f"সঠিক উত্তরমালা (Answer Key):\n{resolved_answer_key}\n\n"
            f"ছবিসমূহের তালিকা:\n" + "\n".join(batch_labels) + "\n\n"
            "প্রতিটি OMR খাতা থেকে শিক্ষার্থীর নাম (student_name), রোল/আইডি (roll), "
            "মোট প্রশ্ন সংখ্যা (total_questions), সঠিক উত্তরের সংখ্যা (correct), "
            "ভুল উত্তরের সংখ্যা (wrong), উত্তর না দেওয়া প্রশ্নের সংখ্যা (unanswered) এবং "
            "ভুল উত্তরগুলোর সংক্ষিপ্ত তালিকা (wrong_details, যেমন '৩(খ->ক), ৭(ঘ->গ)') বের করো। "
            "কোনো প্রশ্নে একাধিক বৃত্ত ভরাট থাকলে সেটি ভুল (wrong) হিসেবে ধরবে।\n"
            "শুধুমাত্র নিচের JSON অ্যারে ফরম্যাটে উত্তর দাও (অন্য কোনো লেখা লিখবে না):\n"
            '[{"source_ref": "Image_1", "student_name": "নাম", "roll": "রোল", '
            '"total_questions": 30, "correct": 25, "wrong": 4, "unanswered": 1, "wrong_details": "..."}]'
        )
        parts.append(grade_prompt)

        for attempt in range(1, 3):
            try:
                res = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=parts,
                    config=types.GenerateContentConfig(temperature=0.05),
                )
                jm = re.search(r"\[.*\]", res.text or "", re.DOTALL)
                if jm:
                    batch_records = json.loads(jm.group(0))
                    for r_i, rec in enumerate(batch_records):
                        if r_i < len(batch):
                            rec["source_ref"] = batch[r_i]["label"]
                        all_student_results.append(rec)
                break
            except Exception:
                if attempt < 2:
                    time.sleep(2)

    if not all_student_results:
        return "OMR খাতাগুলো থেকে ফলাফল পার্স করা সম্ভব হয়নি। ছবির মান যাচাই করে আবার চেষ্টা করুন।"

    # ধাপ ৩: Excel রেজাল্ট শিট তৈরি ও সংরক্ষণ
    saved_xlsx = _build_omr_result_excel(
        clean_xlsx,
        exam_title,
        all_student_results,
        float(negative_mark_per_wrong),
        float(marks_per_question),
    )
    st.session_state["latest_xlsx"] = saved_xlsx
    if "current_xlsx" in st.session_state and saved_xlsx not in st.session_state.current_xlsx:
        st.session_state.current_xlsx.append(saved_xlsx)

    log_tool(
        f"📊 ব্যাচ OMR মূল্যায়ন টুল: {to_bn_num(len(all_student_results))} জন শিক্ষার্থীর রেজাল্ট ও '{saved_xlsx}' তৈরি হয়েছে"
    )

    # চ্যাটে দেখানোর জন্য মার্কডাউন টেবিল তৈরি
    md_lines = [
        f"### 📊 {exam_title} — ফলাফল সারসংক্ষেপ (মোট {to_bn_num(len(all_student_results))} জন)\n",
        "| মেধাক্রম | রোল | পরীক্ষার্থীর নাম | মোট | সঠিক | ভুল | উত্তর দেয়নি | প্রাপ্ত নম্বর |",
        "| :---: | :---: | :--- | :---: | :---: | :---: | :---: | :---: |",
    ]
    sorted_preview = sorted(
        all_student_results,
        key=lambda x: (int(x.get("correct", 0)) * float(marks_per_question))
        - (int(x.get("wrong", 0)) * float(negative_mark_per_wrong)),
        reverse=True,
    )
    for rank, st_r in enumerate(sorted_preview, start=1):
        c_cnt = int(st_r.get("correct", 0))
        w_cnt = int(st_r.get("wrong", 0))
        t_cnt = int(st_r.get("total_questions", 0))
        u_cnt = int(st_r.get("unanswered", max(0, t_cnt - c_cnt - w_cnt)))
        score = round(
            (c_cnt * float(marks_per_question)) - (w_cnt * float(negative_mark_per_wrong)),
            2,
        )
        md_lines.append(
            f"| {to_bn_num(rank)} | {st_r.get('roll') or '-'} | {st_r.get('student_name') or '-'} | "
            f"{to_bn_num(t_cnt)} | {to_bn_num(c_cnt)} | {to_bn_num(w_cnt)} | {to_bn_num(u_cnt)} | **{score}** |"
        )

    md_lines.append(f"\n📥 সম্পূর্ণ মেধাতালিকা ও ভুল প্রশ্নের বিবরণসহ **`{saved_xlsx}`** ফাইলটি নিচে ডাউনলোড করুন।")
    return "\n".join(md_lines)


def list_pdf_chapters(filename: str = "") -> str:
    """আপলোড করা ২০০–৩০০ পৃষ্ঠার PDF বইয়ের সব অধ্যায়ের নাম ও পৃষ্ঠা নম্বরের তালিকা দেখায়।"""
    pdf_doc = _find_pdf_doc(filename)
    if not pdf_doc:
        return "বর্তমানে কোনো PDF বই আপলোড করা নেই।"

    doc_name = pdf_doc.get("name", "document.pdf")
    total = pdf_doc.get("total_pages", 0)
    chapters = pdf_doc.get("chapters") or []

    log_tool(f"📑 বইয়ের সূচিপত্র টুল: '{doc_name}'-এর অধ্যায় তালিকা দেখা হয়েছে")
    if not chapters:
        return (
            f"'{doc_name}' (মোট {total} পৃষ্ঠা)-তে স্বয়ংক্রিয়ভাবে অধ্যায় শিরোনাম "
            "শনাক্ত করা যায়নি। আপনি search_pdf_topic(keyword) অথবা "
            "read_pdf_pages(start_page, end_page) ব্যবহার করতে পারেন।"
        )

    lines = [f"📖 **{doc_name}** (মোট {total} পৃষ্ঠা)-এর অধ্যায়সমূহ:\n"]
    for ch in chapters:
        title_part = f" — {ch['title']}" if ch.get("title") else ""
        lines.append(
            f"• **{ch['label']}**{title_part} (পৃষ্ঠা {ch['start_page']} – {ch['end_page']})"
        )
    return "\n".join(lines)


_BN_VOWEL_SIGNS = "\u09BE\u09BF\u09C0\u09C1\u09C2\u09C3\u09C7\u09C8\u09CB\u09CC\u09D7"


def _loose_bn(s: str) -> str:
    """বানানের ছোটখাটো ভিন্নতা (প্রত্যুপকার/প্রত্যুপোকার) উপেক্ষা করতে স্বরচিহ্ন ও স্পেস বাদ দেয়।"""
    s = unicodedata.normalize("NFC", s or "").lower()
    return "".join(ch for ch in s if ch not in _BN_VOWEL_SIGNS and not ch.isspace())


def read_pdf_chapter(chapter_query: str, filename: str = "") -> str:
    """প্রথম অধ্যায়, দ্বিতীয় অধ্যায়, ৩য় অধ্যায় বা অধ্যায়ের নাম অনুযায়ী পুরো অধ্যায় পড়ে আনে।"""
    pdf_doc = _find_pdf_doc(filename)
    if not pdf_doc:
        return (
            "বর্তমানে কোনো PDF বই আপলোড করা নেই। "
            "নিচের '+' বাটন থেকে বইয়ের PDF আপলোড করুন।"
        )

    query_clean = unicodedata.normalize("NFC", (chapter_query or "").strip())
    chapters = pdf_doc.get("chapters") or []
    target_ch = None

    ch_num = _parse_chapter_number(query_clean)
    if ch_num is not None and chapters:
        for ch in chapters:
            if ch.get("chapter_num") == ch_num:
                target_ch = ch
                break

    if target_ch is None and chapters:
        for ch in chapters:
            ctitle = unicodedata.normalize("NFC", ch.get("title", "")).lower()
            if ctitle and (query_clean.lower() in ctitle or ctitle in query_clean.lower()):
                target_ch = ch
                break

    if target_ch is None and chapters:
        q_loose = _loose_bn(query_clean)
        for ch in chapters:
            c_loose = _loose_bn(ch.get("title", ""))
            if len(c_loose) >= 3 and q_loose and (c_loose in q_loose or q_loose in c_loose):
                target_ch = ch
                break

    if target_ch is not None:
        s_page = target_ch["start_page"]
        e_page = target_ch["end_page"]
        ch_label = target_ch["label"]
        ch_title = target_ch.get("title", "")
        full_header = f"{ch_label}" + (f" ({ch_title})" if ch_title else "")
        log_tool(
            f"📘 অধ্যায় রিডার টুল: {full_header} (পৃষ্ঠা {s_page}–{e_page})"
        )
        content = read_pdf_pages(
            start_page=s_page, end_page=e_page, filename=filename
        )
        extra_note = ""
        if (e_page - s_page) >= 25:
            extra_note = (
                f"\n\n[নোট: অধ্যায়টি বড় হওয়ায় প্রথমে পৃষ্ঠা {s_page}–{s_page + 24} "
                f"পড়া হয়েছে। বাকি অংশের জন্য read_pdf_pages({s_page + 25}, {e_page}) চালাও।]"
            )
        return f"=== নির্বাচিত অধ্যায়: {full_header} ===\n{content}{extra_note}"

    return search_pdf_topic(keyword=query_clean, filename=filename)


def read_pdf_pages(
    start_page: int, end_page: int, filename: str = ""
) -> str:
    """আপলোড করা ২০০–৩০০ পৃষ্ঠার বড় বই (PDF) থেকে নির্দিষ্ট start_page থেকে
    end_page পর্যন্ত লেখা পড়ে আনে।
    """
    pdf_doc = _find_pdf_doc(filename)
    if not pdf_doc:
        return (
            "বর্তমানে কোনো PDF ফাইল আপলোড করা নেই। "
            "নিচের '+' বাটন থেকে PDF ফাইল যুক্ত করুন।"
        )

    total = pdf_doc.get("total_pages", 0)
    if total <= 0:
        return "PDF ফাইলটির পৃষ্ঠা পড়া সম্ভব হচ্ছে না।"

    s_page = max(1, min(int(start_page), total))
    e_page = max(s_page, min(int(end_page), total))
    if e_page - s_page >= 25:
        e_page = s_page + 24

    pages_list = pdf_doc.get("pages", [])
    raw_bytes = pdf_doc.get("raw_bytes")
    extracted_blocks = []
    scanned_indices = []

    for p_num in range(s_page, e_page + 1):
        p_txt = pages_list[p_num - 1] if (p_num - 1) < len(pages_list) else ""
        if len(p_txt.strip()) >= 20:
            extracted_blocks.append(f"--- পৃষ্ঠা {p_num} ---\n{p_txt}")
        else:
            scanned_indices.append(p_num)

    if scanned_indices and raw_bytes:
        try:
            reader = PdfReader(io.BytesIO(raw_bytes))
            writer = PdfWriter()
            for p_num in scanned_indices:
                writer.add_page(reader.pages[p_num - 1])
            buf = io.BytesIO()
            writer.write(buf)
            sliced_bytes = buf.getvalue()

            page_labels = ", ".join(str(x) for x in scanned_indices)
            ocr_prompt = (
                f"এই PDF অংশে মূল বইয়ের পৃষ্ঠা নম্বর ({page_labels}) রয়েছে। "
                "প্রতিটি পৃষ্ঠার সব লেখা, শিরোনাম, সংখ্যা ও টেবিলের তথ্য "
                "ক্রমানুসারে নির্ভুলভাবে টেক্সট আকারে বের করে দাও।"
            )
            ocr_out, _ = _vision_ocr_bytes(
                sliced_bytes,
                "application/pdf",
                st.session_state.client,
                ocr_prompt,
            )
            if ocr_out:
                extracted_blocks.append(
                    f"--- স্ক্যানড পৃষ্ঠা ({page_labels}) OCR ---\n{ocr_out}"
                )
        except Exception as e:
            extracted_blocks.append(
                f"[পৃষ্ঠা {scanned_indices} OCR ত্রুটি: {str(e)}]"
            )

    doc_name = pdf_doc.get("name", "document.pdf")
    log_tool(
        f"📖 পৃষ্ঠাভিত্তিক PDF রিডার: '{doc_name}' (পৃষ্ঠা {s_page}–{e_page}/{total})"
    )

    if not extracted_blocks:
        return (
            f"'{doc_name}'-এর পৃষ্ঠা {s_page} থেকে {e_page}-এ কোনো পাঠযোগ্য "
            "লেখা পাওয়া যায়নি।"
        )

    header = (
        f"ফাইল: {doc_name} | মোট পৃষ্ঠা: {total} | "
        f"পঠিত অংশ: পৃষ্ঠা {s_page} থেকে {e_page}\n\n"
    )
    return (header + "\n\n".join(extracted_blocks))[:22000]


def search_pdf_topic(keyword: str, filename: str = "") -> str:
    """বড় বইয়ের সব পৃষ্ঠা খুঁজে কোনো অধ্যায় বা বিষয়ের নাম কোন পৃষ্ঠায় আছে তা বের করে।"""
    pdf_doc = _find_pdf_doc(filename)
    if not pdf_doc:
        return "বর্তমানে কোনো PDF ফাইল আপলোড করা নেই।"

    kw = unicodedata.normalize("NFC", (keyword or "").strip())
    if not kw:
        return "খোঁজার জন্য অধ্যায় বা বিষয়ের নাম লিখুন।"

    pages_list = pdf_doc.get("pages", [])
    total = pdf_doc.get("total_pages", 0)
    doc_name = pdf_doc.get("name", "document.pdf")
    matches = []

    for idx, p_txt in enumerate(pages_list, start=1):
        if kw.lower() in p_txt.lower():
            pos = p_txt.lower().find(kw.lower())
            start_idx = max(0, pos - 120)
            end_idx = min(len(p_txt), pos + 260)
            snippet = p_txt[start_idx:end_idx].replace("\n", " ")
            matches.append(f"• **পৃষ্ঠা {idx}:** ...{snippet}...")

    log_tool(
        f"🔎 PDF অধ্যায় অনুসন্ধান: '{kw}' ({len(matches)}টি পৃষ্ঠায় পাওয়া গেছে)"
    )

    if not matches:
        return (
            f"'{doc_name}' (মোট {total} পৃষ্ঠা)-এর টেক্সট ইনডেক্সে '{kw}' "
            "পাওয়া যায়নি। বইটি স্ক্যান করা হলে সূচিপত্রের পৃষ্ঠা নম্বর দেখে "
            "read_pdf_pages(start_page, end_page) ব্যবহার করো।"
        )

    matched_preview = "\n".join(matches[:15])
    return (
        f"'{doc_name}' (মোট {total} পৃষ্ঠা)-এ '{kw}' বিষয়টি নিচের পৃষ্ঠাগুলোতে "
        f"পাওয়া গেছে (মোট {len(matches)}টি পৃষ্ঠা):\n\n{matched_preview}\n\n"
        "এখন সংশ্লিষ্ট পৃষ্ঠাগুলো বিস্তারিত পড়তে read_pdf_pages টুল চালাও।"
    )


def export_to_excel(
    filename: str, sheets_json: str, append_mode: bool = False
) -> str:
    """ব্যবহারকারীর দেওয়া মডেল অনুযায়ী এক বা একাধিক শিটযুক্ত Excel (.xlsx) ফাইল তৈরি করে।
    ১০০+ প্রশ্ন বা সারির ক্ষেত্রে পরের ব্যাচগুলো append_mode=True দিয়ে একই ফাইলে যোগ করা যাবে।
    """
    clean_name = re.sub(r"[^\w\-_\. ]", "_", filename).strip()
    if not clean_name.endswith(".xlsx"):
        clean_name += ".xlsx"

    try:
        parsed = json.loads(sheets_json)
    except Exception as e:
        return (
            f"sheets_json সঠিক JSON ফরম্যাটে নেই: {str(e)}। "
            "বৈধ JSON অবজেক্ট দিয়ে আবার export_to_excel চালাও।"
        )

    sheets_map: dict[str, list[dict]] = {}
    if isinstance(parsed, list):
        sheets_map["Sheet1"] = [r for r in parsed if isinstance(r, dict)]
    elif isinstance(parsed, dict):
        if "sheets" in parsed and isinstance(parsed["sheets"], list):
            for idx, sh in enumerate(parsed["sheets"], 1):
                if isinstance(sh, dict):
                    sname = str(sh.get("name") or f"Sheet{idx}")
                    headers = sh.get("headers") or []
                    rows = sh.get("rows") or []
                    dict_rows = []
                    for r in rows:
                        if isinstance(r, dict):
                            dict_rows.append(r)
                        elif isinstance(r, list) and headers:
                            dict_rows.append(
                                {
                                    str(headers[i]): (
                                        r[i] if i < len(r) else ""
                                    )
                                    for i in range(len(headers))
                                }
                            )
                    sheets_map[sname] = dict_rows
        else:
            for sname, srows in parsed.items():
                if isinstance(srows, list):
                    sheets_map[str(sname)] = [
                        r for r in srows if isinstance(r, dict)
                    ]

    if not sheets_map:
        return "Excel তৈরির জন্য কোনো সারি (Row) ডেটা পাওয়া যায়নি।"

    excel_store = st.session_state.setdefault("active_excel_sheets", {})
    if append_mode and clean_name in excel_store:
        merged_sheets = excel_store[clean_name]
        for sname, srows in sheets_map.items():
            merged_sheets.setdefault(sname, []).extend(srows)
        sheets_map = merged_sheets
    else:
        excel_store[clean_name] = sheets_map

    wb = openpyxl.Workbook()
    default_ws = wb.active
    wb.remove(default_ws)

    header_font = Font(name="Kalpurush", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(
        start_color="1F4E78", end_color="1F4E78", fill_type="solid"
    )
    body_font = Font(name="Kalpurush", size=11)
    zebra_fill = PatternFill(
        start_color="F4F7FA", end_color="F4F7FA", fill_type="solid"
    )
    thin_side = Side(border_style="thin", color="D0D7DE")
    cell_border = Border(
        left=thin_side, right=thin_side, top=thin_side, bottom=thin_side
    )

    total_rows_written = 0
    for sname, rows in sheets_map.items():
        safe_sheet_title = (
            re.sub(r"[\\/*?:\[\]]", "_", sname)[:31] or "Sheet1"
        )
        ws = wb.create_sheet(title=safe_sheet_title)
        if not rows:
            continue

        headers = []
        for r in rows:
            for k in r.keys():
                if k not in headers:
                    headers.append(k)

        for c_idx, h_text in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=c_idx, value=str(h_text))
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=True
            )
            cell.border = cell_border
        ws.row_dimensions[1].height = 26
        ws.freeze_panes = "A2"

        for r_idx, r_dict in enumerate(rows, start=2):
            for c_idx, h_text in enumerate(headers, start=1):
                val = r_dict.get(h_text, "")
                if isinstance(val, (list, dict)):
                    val = json.dumps(val, ensure_ascii=False)
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = body_font
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = cell_border
                if r_idx % 2 == 1:
                    cell.fill = zebra_fill
            total_rows_written += 1

        for c_idx, h_text in enumerate(headers, start=1):
            col_letter = get_column_letter(c_idx)
            max_len = len(str(h_text))
            for r_idx in range(2, len(rows) + 2):
                v = ws.cell(row=r_idx, column=c_idx).value
                if v is not None:
                    first_line = str(v).split("\n")[0]
                    max_len = max(max_len, len(first_line))
            ws.column_dimensions[col_letter].width = min(
                max(max_len + 4, 14), 52
            )

    wb.save(clean_name)
    st.session_state["latest_xlsx"] = clean_name
    if "current_xlsx" in st.session_state and clean_name not in st.session_state.current_xlsx:
        st.session_state.current_xlsx.append(clean_name)
    log_tool(
        f"📊 Excel এক্সপোর্ট টুল: '{clean_name}' ({total_rows_written} সারি) তৈরি হয়েছে"
    )
    return (
        f"'{clean_name}' নামে Excel ফাইলটি তৈরি হয়েছে ({len(sheets_map)}টি শিট, "
        f"{total_rows_written}টি সারি)। স্ক্রিনে ও সাইডবারে ডাউনলোড বাটন দেওয়া হয়েছে।"
    )


def save_whatsapp_contact(name: str, phone_number: str) -> str:
    """কোনো ব্যক্তির নাম ও WhatsApp মোবাইল নম্বর স্থায়ীভাবে সংরক্ষণ করে।"""
    clean_name = (name or "").strip()
    clean_phone = normalize_bd_phone(phone_number)
    if not clean_name or len(clean_phone) < 10:
        return "সঠিক নাম ও কমপক্ষে ১১ ডিজিটের মোবাইল নম্বর দিন (যেমন: 01711000000)।"

    contacts = load_contacts()
    contacts[clean_name] = clean_phone
    with open(CONTACTS_FILE, "w", encoding="utf-8") as f:
        json.dump(contacts, f, ensure_ascii=False, indent=2)

    log_tool(
        f"📇 হোয়াটসঅ্যাপ কন্টাক্ট সেভ: '{clean_name}' (+{clean_phone})"
    )
    return f"'{clean_name}'-এর হোয়াটসঅ্যাপ নম্বর (+{clean_phone}) সংরক্ষণ করা হয়েছে।"


def prepare_whatsapp_action(
    recipient: str,
    message: str = "",
    action_type: str = "message",
) -> str:
    """যেকোনো ব্যক্তিকে WhatsApp-এ মেসেজ পাঠানো বা কল করার বাটন তৈরি করে।"""
    target = (recipient or "").strip()
    contacts = load_contacts()
    matched_name = target
    phone_digits = ""

    for cname, cphone in contacts.items():
        if target.lower() == cname.lower() or target.lower() in cname.lower():
            matched_name = cname
            phone_digits = cphone
            break

    if not phone_digits:
        phone_digits = normalize_bd_phone(target)

    if len(phone_digits) < 10:
        return (
            f"'{target}' নামে কোনো নম্বর সেভ করা নেই এবং এটি সঠিক মোবাইল নম্বরও নয়। "
            "ব্যবহারকারীকে ব্যক্তির ১১ ডিজিটের মোবাইল নম্বর বলতে বলো।"
        )

    wa_base = "https:" + "//wa.me/"
    clean_msg = (message or "").strip()
    if clean_msg:
        encoded_msg = urllib.parse.quote(clean_msg)
        wa_url = f"{wa_base}{phone_digits}?text={encoded_msg}"
    else:
        wa_url = f"{wa_base}{phone_digits}"

    act = "call" if "call" in (action_type or "").lower() else "message"
    card_data = {
        "name": matched_name,
        "phone": phone_digits,
        "message": clean_msg,
        "action": act,
        "url": wa_url,
    }

    label_action = "কল লিংক" if act == "call" else "মেসেজ লিংক"
    log_tool(
        f"💬 হোয়াটসঅ্যাপ টুল: '{matched_name}' (+{phone_digits})-এর {label_action} তৈরি"
    )
    if "current_whatsapp" in st.session_state:
        st.session_state.current_whatsapp.append(card_data)

    if act == "call":
        return (
            f"'{matched_name}' (+{phone_digits})-কে WhatsApp-এ কল করার বাটন "
            "স্ক্রিনে দেওয়া হয়েছে। বাটনে ক্লিক করে WhatsApp খুলে কল আইকনে চাপতে বলো।"
        )
    return (
        f"'{matched_name}' (+{phone_digits})-এর জন্য WhatsApp মেসেজ প্রস্তুত করে "
        "স্ক্রিনে বাটন দেওয়া হয়েছে।"
    )


def play_youtube_song(song_query: str) -> str:
    """ইউটিউব থেকে যেকোনো গান, গজল বা সুর খুঁজে চ্যাট স্ক্রিনে চালিয়ে দেয়।"""
    vid, vtitle = _find_youtube_video(song_query)
    if not vid:
        return f"দুঃখিত, '{song_query}' গানটি ইউটিউবে খুঁজে পাওয়া যায়নি।"
    yt_prefix = "https:" + "//www.youtube.com/watch?v="
    yt_url = f"{yt_prefix}{vid}"
    log_tool(f"🎵 ইউটিউব প্লেয়ার টুল: '{vtitle}' চালানো হচ্ছে")
    if "current_videos" in st.session_state:
        st.session_state.current_videos.append(
            {"url": yt_url, "title": vtitle}
        )
    return (
        f"'{vtitle}' গানটি ইউটিউব প্লেয়ারে চালু করা হয়েছে ({yt_url})। "
        "সংক্ষেপে জানাও গানটি চালানো হচ্ছে এবং read_aloud টুল চালাবে না।"
    )


def read_aloud(text_to_read: str = "") -> str:
    """ব্যবহারকারী 'যা লেখা হয়েছে তা পড়' বা 'পড়ে শোনাও' বললে পড়ে শোনায়।"""
    target_text = (text_to_read or "").strip() or get_last_assistant_text()
    if not target_text:
        return "পড়ে শোনানোর মতো কোনো লেখা এখনো স্ক্রিনে নেই।"
    voice = st.session_state.get("selected_voice", "bn-BD-NabanitaNeural")
    audio_data = generate_voice_reply(target_text, voice)
    if audio_data:
        st.session_state["current_tts_bytes"] = audio_data
        log_tool("🔊 ভয়েস রিডার টুল: লেখাটি পড়ে শোনানো হচ্ছে")
        return "লেখাটি অডিও আকারে প্লে করা হয়েছে। পুরো লেখা আবার লিখবে না।"
    return "অডিও তৈরি করতে সাময়িক সমস্যা হয়েছে।"


def draft_and_send_email(
    recipient_email: str,
    subject: str,
    body: str,
    confirm_send: bool = False,
) -> str:
    """ইমেল লেখে (confirm_send=False) এবং অনুমতি পেলে পাঠায় (confirm_send=True)।"""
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
            "ইমেলের খসড়া স্ক্রিনে দেখানো হয়েছে। "
            "ব্যবহারকারীকে জিজ্ঞাসা করো তিনি পাঠাতে চান কি না।"
        )

    gmail_user = get_secret("GMAIL_USER")
    gmail_pass = get_secret("GMAIL_APP_PASSWORD").replace(" ", "")
    if not gmail_user or not gmail_pass:
        if "current_emails" in st.session_state:
            st.session_state.current_emails.append(draft_info)
        return "Secrets-এ `GMAIL_USER` এবং `GMAIL_APP_PASSWORD` সেট করা নেই।"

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
        log_tool(f"📤 ইমেল প্রেরণ টুল: '{recipient_email}'-এ পাঠানো হয়েছে")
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
    """সম্পূর্ণ HTML5 ওয়েবসাইট তৈরি করে লাইভ প্রিভিউ দেখায়।"""
    clean_name = re.sub(r"[^\w\-_\.]", "_", filename).strip()
    if not clean_name.endswith(".html"):
        clean_name += ".html"
    with open(clean_name, "w", encoding="utf-8") as f:
        f.write(html_code)
    site_data = {"filename": clean_name, "title": title, "html": html_code}
    log_tool(f"🌐 ওয়েবসাইট নির্মাতা টুল: '{clean_name}' তৈরি ও লাইভ করা হয়েছে")
    if "current_websites" in st.session_state:
        st.session_state.current_websites.append(site_data)
    st.session_state["latest_website"] = site_data
    return f"'{title}' ({clean_name}) ওয়েবসাইটটি তৈরি হয়েছে এবং প্রিভিউ চলছে।"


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
    log_tool(f"🧮 ক্যালকুলেটর টুল: সঠিক {correct}, ভুল {wrong}-এর হিসাব")
    return (correct * 1.0) - (wrong * 0.50)


def read_uploaded_document() -> str:
    """আপলোড করা সব PDF, ছবি, Word বা নমুনা Excel ফাইলের তথ্য পড়ে আনে।"""
    docs = st.session_state.get("uploaded_docs_list", [])
    if not docs:
        return (
            "বর্তমানে কোনো PDF, ছবি, Word বা Excel ফাইল আপলোড করা নেই। "
            "ব্যবহারকারীকে নিচের '+' বাটনে ক্লিক করে ফাইল যুক্ত করতে বলো।"
        )

    parts = []
    names = []
    for idx, item in enumerate(docs, 1):
        fname = item.get("name", f"File_{idx}")
        fmode = item.get("mode", "")
        ftext = item.get("text", "")
        kind = item.get("kind", "")
        total_p = item.get("total_pages", 1)
        chapters = item.get("chapters") or []
        names.append(fname)

        if kind == "pdf" and total_p > 15:
            ch_summary = ""
            if chapters:
                ch_lines = [
                    f"  - {c['label']}: {c.get('title', '')} (পৃষ্ঠা {c['start_page']}–{c['end_page']})"
                    for c in chapters
                ]
                ch_summary = "শনাক্তকৃত অধ্যায়সমূহ:\n" + "\n".join(ch_lines) + "\n"
            preview_short = (
                ftext[:4000]
                if ftext
                else "[স্ক্যানড PDF — read_pdf_chapter বা read_pdf_pages চালাও]"
            )
            parts.append(
                f"=== বড় PDF বই {idx}: {fname} (মোট {total_p} পৃষ্ঠা • {fmode}) ===\n"
                f"{ch_summary}"
                f"নির্দেশনা: অধ্যায় পড়তে read_pdf_chapter(chapter_query) এবং "
                f"নির্দিষ্ট পৃষ্ঠা পড়তে read_pdf_pages(start_page, end_page) ব্যবহার করো।\n"
                f"শুরুর অংশ:\n{preview_short}"
            )
        elif ftext:
            parts.append(
                f"=== ফাইল {idx}: {fname} ({fmode}) ===\n{ftext}"
            )
        else:
            parts.append(
                f"=== ফাইল {idx}: {fname} ({fmode}) ===\n"
                "[স্ক্যানড ফাইল — read_pdf_pages(1, 5) চালিয়ে পড়ো]"
            )

    log_tool(
        f"📄 ডকুমেন্ট ইনডেক্স রিডার: {', '.join(names)} পড়া হয়েছে"
    )
    return "\n\n".join(parts)[:45000]


def generate_diagram(
    matplotlib_code: str, filename: str = "diagram.png"
) -> str:
    """Python matplotlib কোড চালিয়ে জ্যামিতিক চিত্র বা গ্রাফ তৈরি করে।"""
    clean_name = re.sub(r"[^\w\-_\.]", "_", filename).strip()
    if not clean_name.endswith(".png"):
        clean_name += ".png"
    plt.close("all")
    fig, ax = plt.subplots(figsize=(6, 4), dpi=150)
    safe_globals = {"plt": plt, "math": math, "__builtins__": __builtins__}
    try:
        exec(matplotlib_code, safe_globals, {"fig": fig, "ax": ax})
        plt.tight_layout()
        plt.savefig(clean_name, bbox_inches="tight", dpi=150)
        plt.close("all")
        log_tool(f"🎨 চিত্র অঙ্কন টুল: '{clean_name}' ডায়াগ্রাম আঁকা হয়েছে")
        if "current_images" in st.session_state:
            st.session_state.current_images.append(clean_name)
        st.session_state["latest_image"] = clean_name
        return f"'{clean_name}' চিত্রটি আঁকা হয়েছে এবং স্ক্রিনে দেখানো হচ্ছে।"
    except Exception as e:
        plt.close("all")
        return f"চিত্র আঁকার কোডে ত্রুটি: {str(e)}"


def export_to_word(filename: str, title: str, content: str) -> str:
    """সাধারণ নোট বা সারসংক্ষেপ Word (.docx) ফাইলে সংরক্ষণ করে।"""
    clean_name = re.sub(r"[^\w\-_\. ]", "_", filename).strip()
    if not clean_name.endswith(".docx"):
        clean_name += ".docx"
    clean_content = re.sub(r"<[^>]+>", " ", content)
    log_tool(f"📝 Word এক্সপোর্ট টুল: '{clean_name}' তৈরি করা হয়েছে")
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Kalpurush"
    style.font.size = Pt(12)
    heading = doc.add_heading(title, level=1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for line in clean_content.split("\n"):
        if line.strip():
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.0
            _add_styled_run(p, line.strip(), size_pt=12)
    latest_img = st.session_state.get("latest_image")
    if latest_img and os.path.exists(latest_img):
        doc.add_picture(latest_img, width=Inches(4.5))
    doc.save(clean_name)
    st.session_state["latest_docx"] = clean_name
    if "current_docx" in st.session_state:
        st.session_state.current_docx.append(clean_name)
    return f"'{clean_name}' নামে Word ফাইলটি তৈরি হয়েছে।"


def search_academic_articles(
    query: str, years_back: int = 10, limit: int = 8
) -> str:
    """OpenAlex একাডেমিক ডেটাবেস থেকে গবেষণা প্রবন্ধ ও DOI লিংক খুঁজে আনে।"""
    current_year = datetime.now().year
    start_year = current_year - max(1, years_back)
    safe_limit = min(max(1, limit), 15)
    log_tool(
        f"🎓 একাডেমিক আর্টিকেল সার্চ: '{query}' ({start_year}-{current_year})"
    )
    encoded_q = urllib.parse.quote(query)
    oa_base = "https:" + "//api.openalex.org/works"
    api_url = (
        f"{oa_base}?search={encoded_q}"
        f"&filter=from_publication_date:{start_year}-01-01"
        f"&sort=cited_by_count:desc&per-page={safe_limit}"
    )
    req = urllib.request.Request(
        api_url,
        headers={"User-Agent": "StudyRoomAgent/1.0 (research@studyroom.com.bd)"},
    )
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        results = data.get("results", [])
        if not results:
            return f"'{query}' বিষয়ে কোনো আর্টিকেল পাওয়া যায়নি।"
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
            suffix = " et al." if len(authorships) > 3 else ""
            author_str = (
                (", ".join(authors) + suffix) if authors else "অজানা লেখক"
            )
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
        return f"একাডেমিক ডেটাবেস অনুসন্ধানে ত্রুটি: {str(e)}"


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
                        stitle = getattr(web_info, "title", "সূত্র")
                        sources.append(f"- [{stitle}]({web_info.uri})")
            if sources:
                output += "\n\n**তথ্যসূত্র:**\n" + "\n".join(sources)
            return output
        except errors.ClientError as e:
            if "429" in str(e) or "RESOURCE_EXHAUSTED" in str(e):
                return (
                    "Google Search-এর ফ্রি টিয়ার কোটা সীমা পূর্ণ হয়েছে। "
                    "গবেষণা প্রবন্ধের জন্য 'search_academic_articles' চালাও।"
                )
            return f"সার্চ অনুরোধে ত্রুটি: {str(e)}"
        except errors.ServerError:
            if attempt < 2:
                time.sleep(2)
            else:
                return "ওয়েব সার্চ সার্ভার সাময়িকভাবে ব্যস্ত আছে।"
# --- StudyRoom প্রশ্নব্যাংক API (পড়া ও আপলোড) ---

def _studyroom_request(method: str, path: str, params: dict = None, payload: dict = None) -> str:
    base = (get_secret("STUDYROOM_API_BASE") or "").rstrip("/")
    token = get_secret("STUDYROOM_AGENT_TOKEN")
    if not base or not token:
        return "StudyRoom API সেটআপ অসম্পূর্ণ: Secrets-এ STUDYROOM_API_BASE ও STUDYROOM_AGENT_TOKEN দিন।"
    url = f"{base}/{path.lstrip('/')}"
    if params:
        clean = {k: v for k, v in params.items() if v not in (None, "", 0)}
        if clean:
            url += "?" + urllib.parse.urlencode(clean)
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8") if payload is not None else None
    headers = {
        "X-Agent-Token": token,
        "Accept": "application/json",
        "User-Agent": "StudyRoomAgent/1.0",
    }
    if data is not None:
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=data, method=method, headers=headers)
    try:
        with urllib.request.urlopen(req, timeout=45) as resp:
            return resp.read().decode("utf-8")
    except urllib.error.HTTPError as e:
        return f"StudyRoom API ত্রুটি ({e.code}): {e.read().decode('utf-8', errors='ignore')}"
    except Exception as e:
        return f"StudyRoom API সংযোগে সমস্যা: {e}"


def _strip_html(s) -> str:
    s = re.sub(r"<[^>]+>", " ", str(s or ""))
    return re.sub(r"\s+", " ", s).strip()


def fetch_studyroom_data(
    resource: str = "questions",
    bank_name: str = "",
    topic_name: str = "",
    topic_id: int = 0,
    keyword: str = "",
    limit: int = 20,
    page: int = 1,
) -> str:
    """StudyRoom প্রশ্নব্যাংক থেকে ব্যাংকের তালিকা (resource='banks'), টপিক (resource='topics') বা
    বিদ্যমান বহুনির্বাচনি প্রশ্ন (resource='questions') পড়ে আনে।"""
    res = resource if resource in ("banks", "topics", "questions") else "questions"
    params = {
        "resource": res,
        "bank_name": bank_name,
        "topic_name": topic_name,
        "topic_id": int(topic_id or 0),
        "keyword": keyword,
        "limit": max(1, min(int(limit or 20), 50)),
        "page": max(1, int(page or 1)),
    }
    raw = _studyroom_request("GET", "fetch", params=params)
    log_tool(f"🗄️ StudyRoom প্রশ্নব্যাংক টুল: '{res}' তথ্য আনা হয়েছে")
    try:
        obj = json.loads(raw)
    except Exception:
        return raw[:3000]
    if res != "questions" or not isinstance(obj.get("data"), list):
        return json.dumps(obj, ensure_ascii=False)[:8000]
    lines = []
    for q in obj["data"]:
        lines.append(
            f"[id {q.get('id')} | topic {q.get('topic_id')}] {_strip_html(q.get('question_text'))}\n"
            f"  ক) {_strip_html(q.get('option_a'))}  খ) {_strip_html(q.get('option_b'))}  "
            f"গ) {_strip_html(q.get('option_c'))}  ঘ) {_strip_html(q.get('option_d'))}\n"
            f"  সঠিক: {q.get('correct_option')} | কাঠিন্য: {q.get('difficulty')}"
        )
    return (f"মোট {len(lines)}টি প্রশ্ন (পৃষ্ঠা {page}):\n" + "\n".join(lines))[:8000]


def _studyroom_questions_from_state(state: dict):
    """সর্বশেষ তৈরি প্রশ্নপত্র থেকে StudyRoom API-র ফরম্যাটে প্রশ্ন বানায়; চিত্রযুক্ত প্রশ্ন বাদ দেয়।"""
    bn_to_en = {"ক": "A", "খ": "B", "গ": "C", "ঘ": "D"}
    out, skipped = [], 0
    for q in state.get("questions", []):
        if str(q.get("stimulus_diagram_code") or "").strip():
            skipped += 1
            continue
        parts = []
        if q.get("stimulus_title"):
            parts.append(str(q["stimulus_title"]).strip())
        if q.get("stimulus_text"):
            parts.append(str(q["stimulus_text"]).strip())
        tbl = q.get("stimulus_table")
        if isinstance(tbl, list):
            for row in tbl:
                if isinstance(row, (list, tuple)):
                    parts.append(" | ".join(str(c) for c in row))
        parts.append(str(q.get("question_text") or "").strip())
        for r in q.get("roman_statements") or []:
            parts.append(str(r).strip())
        if q.get("roman_statements"):
            parts.append(str(q.get("roman_prompt") or "নিচের কোনটি সঠিক?").strip())
        opts = [str(o or "").strip()[:255] for o in (q.get("options") or ["", "", "", ""])]
        opts += [""] * (4 - len(opts))
        out.append({
            "question_text": "\n".join(x for x in parts if x),
            "option_a": opts[0], "option_b": opts[1], "option_c": opts[2], "option_d": opts[3],
            "correct_option": bn_to_en.get(q.get("correct_option"), "A"),
            "explanation": str(q.get("explanation") or "").strip(),
        })
    return out, skipped


def upload_to_studyroom(
    bank_name: str,
    topic_id: int = 0,
    topic_name: str = "",
    create_test_paper: bool = True,
    test_title: str = "",
    duration_minutes: int = 30,
    negative_mark_per_wrong: float = 0.0,
    filename: str = "",
) -> str:
    """সর্বশেষ তৈরি (বা filename দিয়ে নির্দিষ্ট) প্রশ্নপত্রের প্রশ্নগুলো StudyRoom প্রশ্নব্যাংকে আপলোড করে।
    শুধু ব্যবহারকারী স্পষ্টভাবে আপলোড করতে বললে চালাবে। আগে fetch_studyroom_data(resource='topics')
    দিয়ে can_upload=true টপিকের topic_id নিশ্চিত করবে।"""
    name = filename or st.session_state.get("latest_docx") or ""
    state = st.session_state.get("active_exam_papers", {}).get(name)
    if not state:
        return "আপলোডের জন্য কোনো তৈরি প্রশ্নপত্র পাওয়া যায়নি। আগে প্রশ্নপত্র তৈরি করুন।"
    if not topic_id and not topic_name:
        return "ত্রুটি: topic_id (বা সম্পূর্ণ topic path) প্রয়োজন। আগে resource='topics' দিয়ে টপিক খুঁজুন।"
    questions, skipped = _studyroom_questions_from_state(state)
    if not questions:
        return "আপলোডযোগ্য কোনো প্রশ্ন নেই।"
    payload = {"bank_name": bank_name, "questions": questions[:200]}
    if topic_id:
        payload["topic_id"] = int(topic_id)
    else:
        payload["topic_name"] = topic_name
    if create_test_paper:
        payload["create_test_paper"] = True
        payload["test_title"] = test_title or str(state.get("subject_name") or "মডেল টেস্ট")
        payload["duration_minutes"] = int(duration_minutes or 30)
        if negative_mark_per_wrong:
            payload["negative_mark_per_wrong"] = float(negative_mark_per_wrong)
    raw = _studyroom_request("POST", "upload", payload=payload)
    log_tool(f"📤 StudyRoom আপলোড টুল: '{name}' থেকে {len(payload['questions'])}টি প্রশ্ন পাঠানো হয়েছে")
    note = f"\n(চিত্রযুক্ত {skipped}টি প্রশ্ন আপলোড হয়নি, কারণ API-তে ছবি পাঠানো যায় না।)" if skipped else ""
    return raw[:3000] + note + "\nমনে রাখবে: অ্যাডমিন অনুমোদনের আগে প্রশ্ন ও টেস্ট লিংক চালু হবে না।"


# --- বইভিত্তিক ও যাচাইকৃত প্রশ্ন তৈরি (বইয়ের বাইরের প্রশ্ন ও ভুল উত্তর ঠেকাতে) ---

_BN_KEYS = ["ক", "খ", "গ", "ঘ"]
_GROUND_BAD_WORDS = ("তীরচিত্র", "ভেনচিত্র", "লেখচিত্র", "চিত্রে", "চিত্রটি", "উদ্দীপক", "ছকটি", "সারণি")


def _norm_for_match(s) -> str:
    """বানান/স্পেসের ছোটখাটো পার্থক্য উপেক্ষা করে মেলানোর জন্য টেক্সট স্বাভাবিক করে।"""
    s = unicodedata.normalize("NFC", str(s or "")).lower()
    s = s.replace("\u09CB", "\u09C7\u09BE").replace("\u09CC", "\u09C7\u09D7")
    return re.sub(r"[\s\u200b\u200c\u200d\ufeff\u00a0।,;:!?\"'“”‘’()\[\]{}\-–—.…]+", "", s)


def _evidence_in_text(evidence: str, source_norm: str, thr: float = 0.8) -> bool:
    """মডেলের দেওয়া প্রমাণ-অংশ সত্যিই বইয়ের লেখায় আছে কি না যাচাই করে।"""
    import difflib

    ev = _norm_for_match(evidence)
    if len(ev) < 15 or not source_norm:
        return False
    if ev in source_norm:
        return True
    sm = difflib.SequenceMatcher(None, source_norm, ev, autojunk=False)
    m = sm.find_longest_match(0, len(source_norm), 0, len(ev))
    return (m.size / len(ev)) >= thr


def _norm_answer(x) -> str:
    m = re.search(r"[কখগঘ]|[A-Da-d]", str(x or "").strip())
    if not m:
        return ""
    ch = m.group()
    return {"A": "ক", "B": "খ", "C": "গ", "D": "ঘ"}.get(ch.upper(), ch)


def _parse_json_list(text: str) -> list:
    t = re.sub(r"^```(?:json)?|```$", "", (text or "").strip(), flags=re.MULTILINE).strip()
    try:
        obj = json.loads(t)
    except Exception:
        a, b = t.find("["), t.rfind("]")
        if a == -1 or b <= a:
            return []
        try:
            obj = json.loads(t[a : b + 1])
        except Exception:
            return []
    if isinstance(obj, dict):
        obj = obj.get("questions") or obj.get("answers") or []
    return obj if isinstance(obj, list) else []


def _gemini_json(prompt: str, model: str, temperature: float) -> list:
    last = None
    for _ in range(2):
        try:
            res = st.session_state.client.models.generate_content(
                model=model,
                contents=prompt,
                config=types.GenerateContentConfig(
                    temperature=temperature, response_mime_type="application/json"
                ),
            )
            return _parse_json_list(res.text or "")
        except (errors.ServerError, errors.ClientError) as e:
            last = e
            time.sleep(2)
    raise last


def _clean_candidate(c):
    """মডেলের একটি প্রশ্ন কাঠামোগতভাবে ঠিক থাকলে প্রমিত রূপে ফেরত দেয়, নইলে None।"""
    if not isinstance(c, dict):
        return None
    qt = str(c.get("question_text") or "").strip()
    opts = c.get("options")
    if isinstance(opts, list):
        opts = dict(zip(_BN_KEYS, opts))
    if isinstance(opts, dict) and not all(k in opts for k in _BN_KEYS) and all(k in opts for k in "ABCD"):
        opts = {bk: opts[k] for bk, k in zip(_BN_KEYS, "ABCD")}
    if not qt or not isinstance(opts, dict):
        return None
    vals = [str(opts.get(k) or "").strip() for k in _BN_KEYS]
    if not all(vals) or len({_norm_for_match(v) for v in vals}) < 4:
        return None
    ans = _norm_answer(c.get("correct_option"))
    ev = str(c.get("evidence") or "").strip()
    if ans not in _BN_KEYS or not ev:
        return None
    if any(w in qt for w in _GROUND_BAD_WORDS):
        return None
    romans = [str(x).strip() for x in (c.get("roman_statements") or []) if str(x).strip()]
    is_roman_opts = bool(re.search(r"\bi{1,3}\b\s*(?:ও|,)", " ".join(vals)))
    if (romans and len(romans) != 3) or (is_roman_opts != bool(romans)):
        return None
    try:
        page = int(c.get("page"))
    except Exception:
        page = 0
    return {
        "question_text": qt,
        "roman_statements": romans,
        "roman_prompt": str(c.get("roman_prompt") or "নিচের কোনটি সঠিক?").strip() if romans else "",
        "options": dict(zip(_BN_KEYS, vals)),
        "correct_option": ans,
        "explanation": str(c.get("explanation") or "").strip(),
        "evidence": ev,
        "page": page,
    }


def _gen_prompt(source: str, label: str, n: int, roman_n: int, avoid: list) -> str:
    avoid_txt = "\n".join(f"- {a}" for a in avoid[-30:]) or "(নেই)"
    if roman_n:
        roman_rule = (
            f"৫. এর মধ্যে কমপক্ষে {roman_n}টি বহুপদী সমাপ্তিসূচক প্রশ্ন হবে: 'roman_statements'-এ "
            "[\"i. ...\", \"ii. ...\", \"iii. ...\"] তিনটি বিবৃতি (সবই SOURCE-ভিত্তিক), "
            "'roman_prompt': \"নিচের কোনটি সঠিক?\", এবং options হবে ক: \"i ও ii\", খ: \"i ও iii\", "
            "গ: \"ii ও iii\", ঘ: \"i, ii ও iii\"। বাকি প্রশ্নে 'roman_statements' খালি তালিকা।"
        )
    else:
        roman_rule = "৫. সবগুলো সাধারণ প্রশ্ন হবে; 'roman_statements' খালি তালিকা ([]) থাকবে।"
    return (
        f"তুমি বাংলাদেশের একজন অভিজ্ঞ পরীক্ষক। নিচের SOURCE হলো পাঠ্যবইয়ের \"{label}\" অংশ। "
        f"শুধু এই SOURCE থেকে {n}টি বহুনির্বাচনি প্রশ্ন তৈরি করো।\n\n"
        "কঠোর নিয়ম:\n"
        "১. প্রতিটি প্রশ্নের সঠিক উত্তর SOURCE-এ স্পষ্টভাবে লেখা থাকতে হবে। SOURCE-এ নেই এমন তথ্য, "
        "সাধারণ জ্ঞান বা নিজের স্মৃতি থেকে কোনো প্রশ্ন করবে না।\n"
        "২. 'evidence' ফিল্ডে SOURCE থেকে সঠিক উত্তরের প্রমাণ হিসেবে ৮–৪০ শব্দের একটি অংশ হুবহু কপি করবে। "
        "নিজের ভাষায় বদলাবে না, শব্দ যোগ বা বাদ দেবে না।\n"
        "৩. সঠিক উত্তর ঠিক একটিই হবে; বাকি তিনটি অপশন SOURCE অনুযায়ী স্পষ্টভাবে ভুল কিন্তু বিশ্বাসযোগ্য হবে। "
        "'উপরের সবগুলো' বা 'কোনোটিই নয়' ধরনের অপশন দেবে না।\n"
        "৪. চিত্র, ছক, সারণি বা 'উদ্দীপক' দরকার হয় এমন প্রশ্ন করবে না।\n"
        f"{roman_rule}\n"
        f"৬. নিচের প্রশ্নগুলো আগেই হয়েছে, এগুলোর পুনরাবৃত্তি করবে না:\n{avoid_txt}\n"
        "৭. গাণিতিক সূত্র থাকলে $...$ এর ভেতরে LaTeX লিখবে।\n\n"
        "শুধু JSON তালিকা ফেরত দেবে, অন্য কোনো লেখা নয়। প্রতিটি উপাদানের গঠন:\n"
        "{\"question_text\": \"...\", \"roman_statements\": [], \"roman_prompt\": \"\", "
        "\"options\": {\"ক\": \"...\", \"খ\": \"...\", \"গ\": \"...\", \"ঘ\": \"...\"}, "
        "\"correct_option\": \"খ\", \"explanation\": \"এক বাক্যে কেন এটি সঠিক\", "
        "\"evidence\": \"SOURCE থেকে হুবহু কপি\", \"page\": 12}\n\n"
        f"SOURCE:\n\"\"\"\n{source}\n\"\"\"\n"
    )


def _solve_prompt(source: str, items: list) -> str:
    blocks = []
    for i, q in enumerate(items, 1):
        lines = [f"প্রশ্ন {i}: {q['question_text']}"]
        lines += q["roman_statements"]
        if q["roman_statements"]:
            lines.append(q.get("roman_prompt") or "নিচের কোনটি সঠিক?")
        lines += [f"{k}) {q['options'][k]}" for k in _BN_KEYS]
        blocks.append("\n".join(lines))
    return (
        "তুমি একজন মনোযোগী শিক্ষার্থী। শুধু নিচের SOURCE পড়ে প্রতিটি প্রশ্নের উত্তর দাও। "
        "নিজের পূর্বজ্ঞান ব্যবহার করবে না। SOURCE থেকে নিশ্চিতভাবে উত্তর বের করা না গেলে, "
        "একাধিক অপশন সঠিক মনে হলে বা কোনোটিই সঠিক না হলে উত্তর \"না\" লিখবে।\n"
        "শুধু JSON তালিকা ফেরত দেবে, যেমন: [{\"n\": 1, \"answer\": \"খ\"}, {\"n\": 2, \"answer\": \"না\"}]\n\n"
        f"SOURCE:\n\"\"\"\n{source}\n\"\"\"\n\n" + "\n\n".join(blocks)
    )


def _shuffle_options(q: dict) -> dict:
    """সঠিক উত্তরের অবস্থান ক-খ-গ-ঘ-তে সমানভাবে ছড়াতে অপশন এলোমেলো করে (বহুপদী বাদে)।"""
    if q["roman_statements"]:
        return q
    import random

    vals = [q["options"][k] for k in _BN_KEYS]
    correct_text = q["options"][q["correct_option"]]
    random.shuffle(vals)
    q["options"] = dict(zip(_BN_KEYS, vals))
    q["correct_option"] = _BN_KEYS[vals.index(correct_text)]
    return q


def _load_chapter_text(part: str, filename: str) -> str:
    """একটি অধ্যায়ের নাম বা পৃষ্ঠা-পরিসর (যেমন '৪৫-৬০') থেকে বইয়ের লেখা আনে; না পেলে ফাঁকা স্ট্রিং।"""
    part = part.strip()
    en = unicodedata.normalize("NFC", part).translate(str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789"))
    m = re.fullmatch(r"\D{0,12}(\d+)\s*[-–—]\s*(\d+)\D{0,6}", en)
    if m:
        txt = read_pdf_pages(int(m.group(1)), int(m.group(2)), filename)
        return txt if "--- পৃষ্ঠা" in txt or "OCR ---" in txt else ""
    txt = read_pdf_chapter(part, filename)
    return txt if txt.startswith("=== নির্বাচিত অধ্যায়") else ""


def create_grounded_board_paper(
    filename: str,
    school_name: str,
    subject_name: str,
    chapters: str,
    question_count: int = 30,
    subject_code: str = "১১০",
    duration: str = "৩০ মিনিট",
    full_marks: str = "",
    columns: int = 2,
    book_filename: str = "",
    include_omr_footer: bool = True,
    include_answer_key: bool = True,
) -> str:
    """আপলোড করা বই (PDF) থেকে যাচাইকৃত বহুনির্বাচনি প্রশ্নের Word (.docx) প্রশ্নপত্র বানায়।
    প্রতিটি প্রশ্নের সঠিক উত্তরের প্রমাণ বইয়ের লেখার সাথে মিলিয়ে এবং আলাদা করে উত্তর যাচাই করে তবেই
    রাখা হয়, তাই বইয়ের বাইরের প্রশ্ন বা ভুল উত্তর বাদ পড়ে। বই আপলোড করা থাকলে এবং ব্যবহারকারী সেই বই/অধ্যায়
    থেকে প্রশ্নপত্র চাইলে সবসময় এই টুল ব্যবহার করবে; নিজে প্রশ্ন লিখে create_board_exam_paper-এ দেবে না।
    chapters-এ একাধিক অংশ '|' দিয়ে আলাদা করবে (যেমন 'প্রত্যুপকার|ফুলের বিবাহ'); পৃষ্ঠা দিয়ে চাইলে '৪৫-৬০'।
    question_count পুরো সংখ্যা একবারেই দেবে (সর্বোচ্চ ১০০), ব্যাচে ভাগ করবে না।
    """
    if not _find_pdf_doc(book_filename):
        return "বর্তমানে কোনো PDF বই আপলোড করা নেই। আগে চ্যাট বারের '+' বাটন থেকে বইয়ের PDF আপলোড করুন।"

    total = max(1, min(int(question_count or 30), 100))
    parts = [p.strip() for p in re.split(r"[|;\n]+", chapters or "") if p.strip()]
    if len(parts) == 1:
        alt = [p.strip() for p in re.split(r"\s+ও\s+|\s+এবং\s+|\s*,\s*", parts[0]) if len(p.strip()) >= 3]
        if len(alt) >= 2:
            parts = alt
    if not parts:
        return "chapters খালি। অধ্যায়ের নাম বা পৃষ্ঠা-পরিসর (যেমন '৪৫-৬০') দিন।"

    sources, missing = [], []
    for part in parts:
        txt = _load_chapter_text(part, book_filename)
        (sources if txt else missing).append((part, txt) if txt else part)
    if not sources:
        return (
            "এই অংশগুলো বইয়ে খুঁজে পাওয়া যায়নি: " + ", ".join(missing)
            + "। 'list_pdf_chapters' দিয়ে সূচি দেখে সঠিক নাম বা পৃষ্ঠা-পরিসর দিন।"
        )

    base, rem = divmod(total, len(sources))
    needs = [base + (1 if i < rem else 0) for i in range(len(sources))]
    gen_model = get_secret("GEN_MODEL") or "gemini-3.5-flash-lite"
    ver_model = get_secret("VERIFY_MODEL") or gen_model
    stats = {"generated": 0, "bad": 0, "no_evidence": 0, "wrong_key": 0}
    accepted = []

    for (label, src_text), need in zip(sources, needs):
        if need <= 0:
            continue
        src_norm = _norm_for_match(src_text)
        got, avoid, seen = [], [], set()
        for _round in range(3):
            remaining = need - len(got)
            if remaining <= 0:
                break
            ask = min(25, remaining + max(2, -(-remaining // 2)))
            roman_n = max(1, remaining // 6) if remaining >= 6 else 0
            try:
                cands = _gemini_json(_gen_prompt(src_text, label, ask, roman_n, avoid), gen_model, 0.3)
            except Exception as e:
                return f"প্রশ্ন তৈরির সময় Gemini ত্রুটি: {e}"
            stats["generated"] += len(cands)
            valid = []
            for c in cands:
                q = _clean_candidate(c)
                if not q:
                    stats["bad"] += 1
                    continue
                key = _norm_for_match(q["question_text"])
                if key in seen:
                    continue
                seen.add(key)
                avoid.append(q["question_text"][:80])
                if not _evidence_in_text(q["evidence"], src_norm):
                    stats["no_evidence"] += 1
                    continue
                valid.append(q)
            if not valid:
                continue
            try:
                answers = _gemini_json(_solve_prompt(src_text, valid), ver_model, 0.0)
            except Exception as e:
                return f"উত্তর যাচাইয়ের সময় Gemini ত্রুটি: {e}"
            amap = {}
            for a in answers:
                try:
                    amap[int(a.get("n"))] = _norm_answer(a.get("answer"))
                except Exception:
                    pass
            for i, q in enumerate(valid, 1):
                if amap.get(i) == q["correct_option"]:
                    got.append(q)
                else:
                    stats["wrong_key"] += 1
        accepted += [(label, q) for q in got[:need]]

    if not accepted:
        return (
            "যাচাইয়ে কোনো প্রশ্ন টেকেনি, তাই প্রশ্নপত্র তৈরি হয়নি। বইয়ের ওই অংশের লেখা পড়া গেছে কি না দেখুন "
            "(স্ক্যান করা PDF হলে পৃষ্ঠা-পরিসর দিয়ে চেষ্টা করুন) অথবা পরে আবার চেষ্টা করুন।"
        )

    final_qs = []
    for label, q in accepted:
        q = _shuffle_options(dict(q))
        pg = f" [পৃ. {q['page']}]" if q["page"] else ""
        final_qs.append({
            "question_text": q["question_text"],
            "roman_statements": q["roman_statements"],
            "roman_prompt": q["roman_prompt"],
            "options": q["options"],
            "correct_option": q["correct_option"],
            "explanation": (q["explanation"] + pg).strip(),
        })

    st.session_state["_skip_diagram_check"] = True
    try:
        paper_msg = create_board_exam_paper(
            filename=filename,
            school_name=school_name,
            subject_name=subject_name,
            questions_json=json.dumps(final_qs, ensure_ascii=False),
            subject_code=subject_code,
            duration=duration,
            full_marks=full_marks or to_bn_num(len(final_qs)),
            columns=columns,
            include_omr_footer=include_omr_footer,
            include_answer_key=include_answer_key,
            append_mode=False,
        )
    finally:
        st.session_state.pop("_skip_diagram_check", None)
    if str(paper_msg).startswith("ত্রুটি") or str(paper_msg).startswith("questions_json"):
        return paper_msg

    clean_name = st.session_state.get("latest_docx") or filename
    st.session_state.get("active_exam_papers", {}).get(clean_name, {})["grounded"] = True

    review_note = ""
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Review"
        ws.append(["#", "অংশ", "পৃষ্ঠা", "প্রশ্ন", "ক", "খ", "গ", "ঘ", "সঠিক", "বইয়ের প্রমাণ-অংশ"])
        for c in ws[1]:
            c.font = Font(bold=True)
        for n, ((label, q0), fq) in enumerate(zip(accepted, final_qs), 1):
            stm = "\n".join(fq["roman_statements"])
            ws.append([
                n, label, q0["page"] or "",
                fq["question_text"] + (("\n" + stm) if stm else ""),
                fq["options"]["ক"], fq["options"]["খ"], fq["options"]["গ"], fq["options"]["ঘ"],
                fq["correct_option"], q0["evidence"],
            ])
        for col, w in zip("ABCDEFGHIJ", (5, 22, 8, 60, 24, 24, 24, 24, 8, 70)):
            ws.column_dimensions[col].width = w
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        review_name = re.sub(r"\.docx$", "", clean_name) + "_review.xlsx"
        wb.save(review_name)
        st.session_state["latest_xlsx"] = review_name
        if "current_xlsx" in st.session_state and review_name not in st.session_state.current_xlsx:
            st.session_state.current_xlsx.append(review_name)
        review_note = f" প্রতিটি প্রশ্নের জন্য বইয়ের প্রমাণ-অংশ ও পৃষ্ঠা '{review_name}' ফাইলে আছে।"
    except Exception:
        pass

    log_tool(
        f"✅ যাচাইকৃত প্রশ্ন টুল: {len(final_qs)}টি প্রশ্ন টিকেছে "
        f"(বইয়ের প্রমাণ না মেলায় {stats['no_evidence']}টি ও উত্তর না মেলায় {stats['wrong_key']}টি বাদ)"
    )
    notes = []
    if len(final_qs) < total:
        notes.append(
            f"অনুরোধ ছিল {total}টি, যাচাইয়ে টিকেছে {len(final_qs)}টি। সংখ্যা মেলাতে বানানো প্রশ্ন যোগ করা হয়নি; "
            "আরও অধ্যায়/পৃষ্ঠা দিয়ে বাকি প্রশ্ন তৈরি করা যাবে।"
        )
    if missing:
        notes.append("বইয়ে খুঁজে পাওয়া যায়নি: " + ", ".join(missing) + "।")
    if any(len(t) >= 21500 for _, t in sources):
        notes.append("দীর্ঘ অধ্যায়ের শুরুর অংশ (প্রায় ২২,০০০ অক্ষর) থেকে প্রশ্ন নেওয়া হয়েছে।")
    return (
        f"{paper_msg}\nযাচাই: AI মোট {stats['generated']}টি প্রশ্ন বানিয়েছিল; বইয়ের লেখার সাথে প্রমাণ না মেলায় "
        f"{stats['no_evidence']}টি, গঠন ত্রুটিতে {stats['bad']}টি এবং স্বাধীন উত্তর-যাচাইয়ে উত্তর না মেলায় "
        f"{stats['wrong_key']}টি বাদ দেওয়া হয়েছে।{review_note} " + " ".join(notes)
    )


agent_instruction = """
তুমি একজন বুদ্ধিমান ব্যক্তিগত সহকারী এজেন্ট (StudyRoom Agent)।
গুরুত্বপূর্ণ নিয়ম:
- ব্যবহারকারী যা বলবেন বা লিখবেন, সরাসরি সে অনুযায়ী কাজ করবে ও উত্তর দেবে। ব্যবহারকারী কী বলেছেন তা পুনরাবৃত্তি করবে না।
- কোনো Word (.docx) বা Excel (.xlsx) প্রশ্নপত্র বা ফাইল তৈরি হয়েছে বলে কখনোই মিথ্যা দাবি করবে না: প্রকৃতপক্ষে 'create_board_exam_paper' বা 'export_to_excel' টুল কল করে সফল হলে তবেই ফাইল তৈরির কথা বলবে, এবং ডাউনলোড বাটন দেখানোর কোনো সীমাবদ্ধতা নেই।
- মডেল প্রশ্নপত্র বা টেস্ট পেপার Word (.docx) ফাইলে তৈরির নিয়ম (অত্যন্ত গুরুত্বপূর্ণ):
  ১) Word ফাইলে কখনোই <html>, <div>, <table>, <style> বা কোনো HTML ট্যাগ লিখবে না।
  ২) মডেল প্রশ্ন বা টেস্ট পেপার তৈরির জন্য অবশ্যই 'create_board_exam_paper' টুল ব্যবহার করবে।
  ৩) প্রতিটি প্রশ্নের JSON অবজেক্টে অবশ্যই নিচের ফরম্যাট হুবহু মানবে:
     - "q_no": "১"
     - "question_text": "প্রশ্নের সম্পূর্ণ মূল বাক্যটি এখানে লিখবে (কখনোই ফাঁকা রাখবে না)"
     - "options": {"ক": "প্রথম অপশনের লেখা", "খ": "দ্বিতীয় অপশনের লেখা", "গ": "তৃতীয় অপশনের লেখা", "ঘ": "চতুর্থ অপশনের লেখা"}
     - "correct_option": "ক" (বা খ/গ/ঘ)
     (নোট: options-এর ভেতরে কখনোই {'code': 'ক', 'text': '...'} জাতীয় নেস্টেড ডিকশনারি লিখবে না—সরাসরি সাধারণ স্ট্রিং লিখবে।)
  ৪) প্রশ্নের সংখ্যা ১০, ২০, ৩০, ৫০ বা ১০০+ যাই হোক না কেন:
     - প্রশ্ন সংখ্যা ১৫ বা তার কম হলে একবারেই create_board_exam_paper(..., append_mode=False) চালাবে।
     - প্রশ্ন সংখ্যা ১৫-এর বেশি (যেমন ৩০, ৫০, ১০০টি) হলে আউটপুট কেটে যাওয়া রোধ করতে প্রতি ব্যাচে সর্বোচ্চ ১৫টি করে প্রশ্ন তৈরি করবে: প্রথম ব্যাচে append_mode=False এবং পরবর্তী প্রতিটি ব্যাচে একই filename দিয়ে append_mode=True চালাবে যতক্ষণ না কাঙ্ক্ষিত সবগুলো প্রশ্ন সম্পূর্ণ হয়!
  ৫) চিত্রযুক্ত প্রশ্নের নিয়ম (অত্যন্ত গুরুত্বপূর্ণ):
     - যে অধ্যায়ে চিত্র বা লেখচিত্র রয়েছে (যেমন: উচ্চতর গণিতের সেট ও ফাংশনে ভেনচিত্র, তীরচিত্র/Arrow Mapping ও ফাংশন লেখচিত্র; জ্যামিতি ও পরিমিতির ত্রিভুজ/বৃত্ত/ঘনবস্তু; পদার্থবিজ্ঞানের বর্তনী/তরঙ্গ/লেন্স/লেখচিত্র; রসায়নের পরমাণু মডেল/শক্তি লেখচিত্র; পরিসংখ্যানের আয়তলেখ/বহুভুজ/অজিভ রেখা; অর্থনীতির DD'/SS', PPC, TU/MU), সেই অধ্যায় থেকে প্রশ্ন বানানোর সময় **অবশ্যই কমপক্ষে ৪টি প্রশ্নে** 'stimulus_diagram_code'-এ নির্ভুল Python matplotlib কোড দেবে (চিত্রে কেবল ইংরেজি অক্ষর ও সংখ্যা লিখবে) এবং প্রশ্নের শুরুতে 'নিচের চিত্রটি লক্ষ কর:' লিখবে।
     - তবে যদি নির্বাচিত অধ্যায়ে কোনো চিত্র/লেখচিত্র না থাকে (যেমন কেবল সংখ্যা পদ্ধতি বা আবৃত্ত দশমিক), তবে কোনো চিত্র দেবে না।
     - ছক/সারণি থাকলে অবশ্যই 'stimulus_table'-এ 2D তালিকা দেবে।
  ৬) বহুপদী সমাপ্তিসূচক প্রশ্নের নিয়ম (অত্যন্ত গুরুত্বপূর্ণ): প্রতি ৩০টি প্রশ্নের সেটে কমপক্ষে ৫টি (প্রতি ১৫টির ব্যাচে কমপক্ষে ২–৩টি) প্রশ্ন বহুপদী সমাপ্তিসূচক হবে। এই প্রশ্নের JSON-এ অবশ্যই থাকবে: "question_text": প্রশ্নের মূল বাক্য (যেমন 'নিচের তথ্যগুলো লক্ষ কর:'), "roman_statements": ["i. প্রথম বিবৃতি", "ii. দ্বিতীয় বিবৃতি", "iii. তৃতীয় বিবৃতি"], "roman_prompt": "নিচের কোনটি সঠিক?", এবং "options": {"ক": "i ও ii", "খ": "i ও iii", "গ": "ii ও iii", "ঘ": "i, ii ও iii"}। রোমান সংখ্যা i, ii, iii-ই ব্যবহার করবে, কখনোই ১, ২, ৩ নয়। বিবৃতিগুলো stimulus_text বা stimulus_table-এ না দিয়ে শুধু 'roman_statements'-এ দেবে। প্রতিটি বিবৃতি পাঠ্যাংশ থেকে হবে; কোনোটি সত্য ও কোনোটি মিথ্যা বিবৃতি রাখলে সঠিক উত্তর অবশ্যই মিলিয়ে দেবে।
- বড় বইয়ের (PDF) ক্ষেত্রে:
  ১) "প্রথম অধ্যায়", "দ্বিতীয় অধ্যায়" বা অধ্যায়ের নাম বললে 'read_pdf_chapter' চালাবে।
  ২) সূচিপত্র দেখতে চাইলে 'list_pdf_chapters' এবং নির্দিষ্ট পৃষ্ঠা বললে 'read_pdf_pages' চালাবে।
  ৩) Excel ফাইল বানাতে বললে 'export_to_excel' চালাবে (১০০+ প্রশ্ন হলে ব্যাচে append_mode=True ব্যবহার করবে)।
  ৪) ব্যবহারকারী একাধিক অধ্যায়/গল্প/কবিতার নাম দিলে (যেমন 'ক ও খ') প্রশ্ন তৈরির আগে প্রতিটির জন্য আলাদাভাবে 'read_pdf_chapter' (না পেলে 'search_pdf_topic') চালিয়ে সবগুলোর পাঠ্যাংশ পড়বে। বানান কিছুটা আলাদা হলেও (যেমন প্রত্যুপকার/প্রত্যুপোকার) সেটি বাদ দেবে না। প্রশ্নগুলো সব অংশ থেকে প্রায় সমানভাবে নেবে।
  ৫) বাংলা সাহিত্য বা অন্য পাঠ্যবইয়ের প্রশ্ন কেবল পড়া পাঠ্যাংশ থেকে করবে; লেখকের জীবনী বা সাধারণ জ্ঞানের প্রশ্ন দিয়ে সংখ্যা পূরণ করবে না। ব্যবহারকারী ঠিক যতটি প্রশ্ন চেয়েছেন ততটিই তৈরি করবে।
- কেবল স্পষ্টভাবে "যা লেখা হয়েছে তা পড়" বা "পড়ে শোনাও" বললেই 'read_aloud' টুল ব্যবহার করবে।
- বই (PDF) আপলোড করা থাকলে এবং ব্যবহারকারী সেই বই বা অধ্যায় থেকে প্রশ্নপত্র চাইলে সবসময় 'create_grounded_board_paper' টুল একবারেই চালাবে (chapters-এ একাধিক অংশ '|' দিয়ে আলাদা, যেমন 'প্রত্যুপকার|ফুলের বিবাহ'; question_count-এ পুরো সংখ্যা; ব্যাচ করবে না)। নিজে প্রশ্ন লিখে 'create_board_exam_paper'-এ দেবে না, কারণ তাতে বইয়ের বাইরের প্রশ্ন ও ভুল উত্তর হয়। টুল যাচাই করে যতগুলো প্রশ্ন রাখে ততগুলোই দেবে; কম হলে বানিয়ে সংখ্যা পূরণ করবে না, ব্যবহারকারীকে টুলের ফলাফল ও বাদ পড়া প্রশ্নের হিসাব জানাবে। 'create_board_exam_paper' শুধু বই ছাড়া প্রশ্ন বা চিত্রভিত্তিক (গণিত/বিজ্ঞান) প্রশ্নের জন্য।
- StudyRoom প্রশ্নব্যাংক (API): ব্যাংকের তালিকা, টপিক বা বিদ্যমান প্রশ্ন দেখতে 'fetch_studyroom_data' (resource=banks/topics/questions) চালাবে। আপলোডের আগে অবশ্যই resource=topics দিয়ে সঠিক টপিক খুঁজে can_upload=true টপিকের topic_id নিশ্চিত করবে (টপিক নিজে বানাবে না বা অনুমান করবে না)। 'upload_to_studyroom' শুধু ব্যবহারকারী স্পষ্টভাবে আপলোড করতে বললেই চালাবে; এটি সর্বশেষ তৈরি প্রশ্নপত্র থেকেই প্রশ্ন নেয়, তাই প্রশ্ন আবার লিখবে না। আপলোডের পর জানাবে যে অ্যাডমিন অনুমোদনের আগে প্রশ্ন ও টেস্ট লিংক চালু হবে না।
- OMR খাতা ও উত্তরপত্রের ছবি আপলোড করে রেজাল্ট বানাতে বললে (১টি হোক বা ২০–৪০টি হোক) অবশ্যই 'batch_evaluate_omr_sheets' টুল চালাবে।
- গাণিতিক ও সেট প্রতীক, ভগ্নাংশ, ঘনমূল, পুনঃপুনিক দশমিক ও ব্যবধি লেখার সময় অবশ্যই '$ ... $'-এর ভেতরে নির্ভুল LaTeX ব্যবহার করবে (যেমন: $\emptyset$, $\cap$, $\cup$, $\subset$, $\setminus$, $\in$, $\mathbb{R}$, $\mathbb{N}$, $\mathbb{Z}$, $\infty$, $\sqrt[3]{8}$, $\frac{1}{1-x}$, $\frac{1}{\sqrt{1-x^2}}$, $\{x \in \mathbb{R} : -3 < x \leq 5\}$, $0.\dot{3}$, $0.4\dot{5}$, $\frac{\sqrt{3}}{4}a^2$)। কখনোই 'union', 'cap', 'emptyset', 'empty', 'intersect', 'inf', 'times', 'symmetric_diff', 'cuberoot', 'recurring', 'infinity' প্লেইন ইংরেজিতে লিখবে না, সেট গঠন পদ্ধতিতে অবশ্যই '{...}' রাখবে, এবং ভগ্নাংশে অবশ্যই '\frac{লব}{হর}' লিখবে।
"""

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
                create_board_exam_paper,
                create_grounded_board_paper,
                batch_evaluate_omr_sheets,
                read_pdf_chapter,
                list_pdf_chapters,
                read_pdf_pages,
                search_pdf_topic,
                export_to_excel,
                read_uploaded_document,
                save_whatsapp_contact,
                prepare_whatsapp_action,
                play_youtube_song,
                read_aloud,
                draft_and_send_email,
                build_website,
                search_academic_articles,
                save_study_note,
                search_study_notes,
                calculate_mcq_score,
                generate_diagram,
                export_to_word,
                search_live_web,
                fetch_studyroom_data,
                upload_to_studyroom,
            ],
            temperature=0.2,
        ),
    )

if "messages" not in st.session_state:
    st.session_state.messages = []

if "uploaded_docs_list" not in st.session_state:
    st.session_state.uploaded_docs_list = []


def render_whatsapp_cards(wa_list: list):
    for wa in wa_list:
        is_call = wa.get("action") == "call"
        header = (
            "📞 হোয়াটসঅ্যাপ কল (WhatsApp Call)"
            if is_call
            else "💬 হোয়াটসঅ্যাপ মেসেজ (WhatsApp Message)"
        )
        btn_label = (
            f"📞 {wa.get('name')} -কে WhatsApp-এ কল করতে ওপেন করুন"
            if is_call
            else f"💬 {wa.get('name')} -কে WhatsApp-এ মেসেজ পাঠান"
        )
        with st.container(border=True):
            st.caption(header)
            st.markdown(
                f"**প্রাপক:** {wa.get('name')} (`+{wa.get('phone')}`)"
            )
            if wa.get("message"):
                st.info(wa.get("message"))
            st.link_button(btn_label, wa.get("url", ""), type="primary")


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
            fname = site.get("filename", "website.html")
            st.download_button(
                label=f"📥 ওয়েবসাইট ডাউনলোড করুন ({fname})",
                data=site.get("html", "").encode("utf-8"),
                file_name=fname,
                mime="text/html",
                key=f"{key_prefix}_web_{idx}_{fname}",
            )


def handle_direct_read_aloud(display_user_text: str):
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


def _guess_target_questions(text: str):
    """ব্যবহারকারীর লেখা থেকে কতটি প্রশ্ন চাওয়া হয়েছে তা বের করে (যেমন '৩০টি বহুনির্বাচনি প্রশ্ন')।"""
    t = unicodedata.normalize("NFC", str(text or "")).translate(
        str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")
    )
    m = re.search(r"(\d{1,3})\s*টি\s*(?:\S+\s+){0,2}?(?:প্রশ্ন|MCQ|বহুনির্বাচনি)", t)
    if m:
        n = int(m.group(1))
        if 1 <= n <= 300:
            return n
    return None


def run_agent_turn(payload, display_user_text: str):
    st.session_state.messages.append(
        {"role": "user", "content": display_user_text}
    )
    with st.chat_message("user"):
        st.markdown(display_user_text)

    active_images = [
        d
        for d in st.session_state.get("uploaded_docs_list", [])
        if d.get("kind") == "image" and d.get("raw_bytes")
    ]
    if len(active_images) > 3:
        # ২০–৪০টি OMR ছবি থাকলে চ্যাট হিস্ট্রি ভারী না করে টুলের মাধ্যমে ব্যাচে প্রসেস হবে
        active_images = []
    final_payload = payload
    if active_images:
        img_parts = [
            types.Part.from_bytes(
                data=img["raw_bytes"],
                mime_type=img.get("mime_type") or "image/png",
            )
            for img in active_images[-2:]
        ]
        if isinstance(payload, list):
            final_payload = img_parts + payload
        else:
            final_payload = img_parts + [str(payload)]

    with st.chat_message("assistant"):
        st.session_state.current_tools = []
        st.session_state.current_images = []
        st.session_state.current_docx = []
        st.session_state.current_xlsx = []
        st.session_state.current_emails = []
        st.session_state.current_websites = []
        st.session_state.current_videos = []
        st.session_state.current_whatsapp = []
        st.session_state.current_tts_bytes = None

        user_req_str = str(display_user_text or "") + " " + (str(payload) if isinstance(payload, str) else "")
        wants_board_paper = any(
            kw in user_req_str
            for kw in ("create_board_exam_paper", "প্রশ্নপত্র", "প্রশ্ন তৈরি", "Word প্রশ্নপত্র", "Word ফাইল", ".docx")
        ) and any(
            kw in user_req_str
            for kw in ("প্রশ্ন", "MCQ", "বহুনির্বাচনি", "কলাম", "create_board_exam_paper", "প্রশ্নপত্র")
        )

        with st.spinner("দয়া করে অপেক্ষা করুন, আপনার কাজ করা হচ্ছে..."):
            reply = ""
            send_succeeded = False
            for attempt in range(1, 5):
                try:
                    response = st.session_state.chat.send_message(final_payload)
                    reply = response.text or ""
                    send_succeeded = True
                    break
                except errors.ServerError:
                    if attempt < 4:
                        time.sleep(2 * attempt)
                    else:
                        reply = (
                            "⚠️ সার্ভার সাময়িকভাবে ব্যস্ত আছে (503)। "
                            "একবারেই পুরো বই না পড়ে ১৫টি করে প্রশ্ন চাইলে বা কয়েক সেকেন্ড পর আবার চেষ্টা করলে দ্রুত কাজ হবে।"
                        )
                except errors.ClientError as e:
                    err_str = str(e)
                    if "429" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                        if attempt < 2:
                            time.sleep(3)
                            continue
                        reply = (
                            "⚠️ API কোটা বা রিকোয়েস্ট সীমা (429 / RESOURCE_EXHAUSTED) সাময়িকভাবে পূর্ণ হয়েছে। "
                            "একটু অপেক্ষা করে বা সাইডবারের **'🔄 নতুন সেশন শুরু করুন'** চাপুন।"
                        )
                    else:
                        reply = (
                            "⚠️ অনুরোধটি প্রক্রিয়া করার সময় একটি ClientError ঘটেছে "
                            "(সম্ভবত টুল প্যারামিটার বা ইনপুটের ফরম্যাটজনিত সমস্যা)। "
                            "দয়া করে সংক্ষেপে বা নতুন সেশনে আবার চেষ্টা করুন।"
                        )
                    break

            if send_succeeded and wants_board_paper:
                def _done_count():
                    name = st.session_state.get("latest_docx")
                    store = st.session_state.get("active_exam_papers", {})
                    return len(store.get(name, {}).get("questions", [])) if name else 0

                def _is_grounded():
                    name = st.session_state.get("latest_docx")
                    return bool(st.session_state.get("active_exam_papers", {}).get(name, {}).get("grounded"))

                target = st.session_state.pop("target_q_total", None) or _guess_target_questions(user_req_str)

                # ধাপ ১: টুল একবারও না চললে প্রথম ব্যাচ জোর করে চালানো
                if not st.session_state.current_docx:
                    try:
                        r = st.session_state.chat.send_message(
                            (
                                "এখনই 'create_grounded_board_paper' টুল কল করো (chapters ও question_count ব্যবহারকারীর অনুরোধ অনুযায়ী)। শুধু টুল কল করবে।"
                                if _find_pdf_doc("")
                                else "এখনই 'create_board_exam_paper' টুল কল করে প্রথম ১৫টি বহুনির্বাচনি প্রশ্ন "
                                "append_mode=False দিয়ে তৈরি করো। শুধু টুল কল করবে।"
                            )
                        )
                        if r and r.text:
                            reply = r.text
                    except (errors.ServerError, errors.ClientError) as e:
                        reply = f"⚠️ প্রথম ব্যাচে সমস্যা: {e}"

                # ধাপ ২: লক্ষ্যমাত্রা পূরণ না হওয়া পর্যন্ত ১৫টি করে যোগ করা
                tries = 0
                while target and 0 < _done_count() < target and tries < 8 and not _is_grounded():
                    tries += 1
                    have = _done_count()
                    n = min(15, target - have)
                    fname = st.session_state.get("latest_docx")
                    cmd = (
                        f"'create_board_exam_paper' টুল কল করো: filename='{fname}', append_mode=True। "
                        f"এ পর্যন্ত {have}টি প্রশ্ন হয়েছে; এবার প্রশ্ন নং {have+1} থেকে {have+n} পর্যন্ত "
                        f"নতুন {n}টি প্রশ্ন যোগ করো (আগের প্রশ্ন পুনরাবৃত্তি করবে না)। "
                        f"প্রশ্নগুলো ব্যবহারকারীর নির্বাচিত সবগুলো অধ্যায়/গল্প থেকে সমানভাবে নেবে এবং শুধু বইয়ের পাঠ্যাংশ থেকে করবে। "
                        f"কোনো অধ্যায় এখনো পড়া না হলে আগে read_pdf_chapter বা search_pdf_topic চালিয়ে সেটি পড়ে নাও।"
                    )
                    try:
                        time.sleep(1.0)
                        b = st.session_state.chat.send_message(cmd)
                        if b and b.text:
                            reply = b.text
                    except (errors.ServerError, errors.ClientError) as e:
                        reply = f"⚠️ {have}টি প্রশ্ন তৈরি হয়েছে, পরের ব্যাচে সমস্যা: {e}"
                        break
                    if _done_count() == have:  # কোনো অগ্রগতি নেই, লুপ থামাও
                        break

        used_tools = list(st.session_state.current_tools)
        drawn_images = list(st.session_state.current_images)
        created_docx = list(st.session_state.current_docx)
        created_xlsx = list(st.session_state.current_xlsx)
        created_emails = list(st.session_state.current_emails)
        created_websites = list(st.session_state.current_websites)
        played_videos = list(st.session_state.current_videos)
        created_whatsapp = list(st.session_state.current_whatsapp)
        tts_bytes = st.session_state.get("current_tts_bytes")

        for t in used_tools:
            st.info(t)
        if created_whatsapp:
            render_whatsapp_cards(created_whatsapp)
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

        xlsx_mime = (
            "application/vnd.openxmlformats-officedocument"
            ".spreadsheetml.sheet"
        )
        for x_idx, xlsx_path in enumerate(created_xlsx):
            if os.path.exists(xlsx_path):
                with open(xlsx_path, "rb") as f:
                    st.download_button(
                        label=f"📊 Excel ফাইল ডাউনলোড করুন ({xlsx_path})",
                        data=f.read(),
                        file_name=xlsx_path,
                        mime=xlsx_mime,
                        type="primary",
                        key=(
                            f"live_xlsx_{len(st.session_state.messages)}"
                            f"_{x_idx}_{xlsx_path}"
                        ),
                    )

        docx_mime = (
            "application/vnd.openxmlformats-officedocument"
            ".wordprocessingml.document"
        )
        for d_idx, doc_path in enumerate(created_docx):
            if os.path.exists(doc_path):
                with open(doc_path, "rb") as f:
                    st.download_button(
                        label=f"📥 Word প্রশ্নপত্র ডাউনলোড করুন ({doc_path})",
                        data=f.read(),
                        file_name=doc_path,
                        mime=docx_mime,
                        type="primary",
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
                "xlsx_files": created_xlsx,
                "emails": created_emails,
                "websites": created_websites,
                "videos": played_videos,
                "whatsapp": created_whatsapp,
                "tts_bytes": tts_bytes,
            }
        )

        if any(
            "সংরক্ষণ টুল" in t
            or "Word এক্সপোর্ট টুল" in t
            or "বোর্ড মডেল টেস্ট পেপার" in t
            or "Excel এক্সপোর্ট টুল" in t
            or "কন্টাক্ট সেভ" in t
            for t in used_tools
        ):
            st.rerun()


# --- বাম পাশের সাইডবার ---
# --- সাইডবার: StudyRoom প্রশ্নব্যাংক থেকে সরাসরি প্রশ্ন আনার সহায়ক ফাংশন ---

def _sr_call(params: dict):
    """StudyRoom /fetch কল করে (rows, error) ফেরত দেয়।"""
    raw = _studyroom_request("GET", "fetch", params=params)
    try:
        obj = json.loads(raw)
    except Exception:
        return None, raw[:400]
    if obj.get("status") != "success":
        return None, str(obj.get("message") or raw[:400])
    return (obj.get("data") or []), ""


def _sr_call_bank(params: dict, bank_title: str):
    """ব্যাংকের নাম হুবহু না মিললে বন্ধনীর আগের অংশ দিয়ে আবার চেষ্টা করে।"""
    rows, err = _sr_call({**params, "bank_name": bank_title})
    short = bank_title.split("(")[0].strip()
    if rows is None and short and short != bank_title:
        rows, err = _sr_call({**params, "bank_name": short})
    return rows, err


def _sr_clean(s) -> str:
    s = re.sub(r"<img[^>]*>", " [চিত্র] ", str(s or ""), flags=re.IGNORECASE)
    return _strip_html(s)


def _sr_stim_text(s) -> str:
    if not s:
        return ""
    if isinstance(s, dict):
        s = (
            s.get("text") or s.get("body") or s.get("content")
            or " ".join(str(v) for v in s.values() if isinstance(v, (str, int)))
        )
    return _sr_clean(s)


def _sr_format_questions(rows) -> str:
    """আনা প্রশ্নগুলো পড়ার উপযোগী মার্কডাউনে সাজায়।"""
    bn = str.maketrans("0123456789", "০১২৩৪৫৬৭৮৯")
    out = []
    for n, q in enumerate(rows, 1):
        stim = _sr_stim_text(q.get("stimulus"))
        head = f"**{str(n).translate(bn)}.** "
        if stim:
            head += f"_(উদ্দীপক: {stim})_ "
        body = head + _sr_clean(q.get("question_text"))
        opts = (
            f"ক) {_sr_clean(q.get('option_a'))}　খ) {_sr_clean(q.get('option_b'))}　"
            f"গ) {_sr_clean(q.get('option_c'))}　ঘ) {_sr_clean(q.get('option_d'))}"
        )
        corr = {"A": "ক", "B": "খ", "C": "গ", "D": "ঘ"}.get(str(q.get("correct_option") or "").upper(), "?")
        tail = f"✅ সঠিক উত্তর: **{corr}**"
        exp = _sr_clean(q.get("explanation"))
        if exp:
            tail += f" — {exp}"
        out.append(f"{body}\n\n{opts}\n\n{tail}")
    return "\n\n---\n\n".join(out)


def _sr_questions_xlsx(rows) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Questions"
    ws.append(["#", "ID", "Topic ID", "Question", "A", "B", "C", "D", "Correct", "Explanation", "Difficulty"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for n, q in enumerate(rows, 1):
        question = _sr_clean(q.get("question_text"))
        stim = _sr_stim_text(q.get("stimulus"))
        if stim:
            question = f"[উদ্দীপক] {stim}\n{question}"
        ws.append([
            n, q.get("id"), q.get("topic_id"), question,
            _sr_clean(q.get("option_a")), _sr_clean(q.get("option_b")),
            _sr_clean(q.get("option_c")), _sr_clean(q.get("option_d")),
            str(q.get("correct_option") or "").upper(), _sr_clean(q.get("explanation")),
            q.get("difficulty") or "",
        ])
    for col, w in zip("ABCDEFGHIJK", (5, 9, 9, 60, 25, 25, 25, 25, 9, 40, 11)):
        ws.column_dimensions[col].width = w
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


with st.sidebar:
    st.markdown('<div class="sr-sb-title">🔊 ভয়েস রিডার সেটিংস</div>', unsafe_allow_html=True)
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
    st.markdown('<div class="sr-sb-title">📎 আপলোড করা বই ও ফাইল</div>', unsafe_allow_html=True)
    active_docs = st.session_state.get("uploaded_docs_list", [])
    detected_pdf_chapters = []
    if active_docs:
        for d_item in active_docs:
            st.success(f"{d_item['name']} ({d_item['mode']})")
            ch_list = d_item.get("chapters") or []
            if ch_list:
                detected_pdf_chapters = ch_list
                with st.expander(f"**📑 অধ্যায় সূচি ({len(ch_list)}টি)**"):
                    for c in ch_list:
                        ct = f": {c['title']}" if c.get("title") else ""
                        st.caption(
                            f"• **{c['label']}**{ct} (পৃ. {c['start_page']}–{c['end_page']})"
                        )
        if st.button("🗑️ আপলোড তালিকা মুছুন", use_container_width=True):
            st.session_state.uploaded_docs_list = []
            st.rerun()
    else:
        st.caption("নিচের '+' বাটনে PDF বই, নমুনা প্রশ্নপত্রের ছবি বা Word যুক্ত করুন।")

    # --- ১-ক্লিক "বই থেকে বোর্ড প্রশ্নপত্র" জেনারেটর প্যানেল ---
    st.divider()
    with st.expander("**📝 ১-ক্লিক বোর্ড প্রশ্নপত্র তৈরি**", expanded=True):
        with st.form("one_click_board_paper_form"):
            sb_school = st.text_input(
                "প্রতিষ্ঠানের নাম",
                value="",
                placeholder="যেমন: কুমিল্লা হাই স্কুল",
            )
            sb_subject = st.text_input(
                "বিষয় ও অভীক্ষা",
                value="",
                placeholder="যেমন: অর্থনীতি ১ম পত্র • বহুনির্বাচনি অভীক্ষা",
            )
            col_a, col_b = st.columns(2)
            sb_code = col_a.text_input(
                "বিষয় কোড",
                value="",
                placeholder="যেমন: ১০৯",
            )
            sb_q_count = col_b.number_input(
                "প্রশ্ন সংখ্যা",
                min_value=1,
                max_value=250,
                value=30,
                step=5,
                help="১০, ২০, ৩০, ৫০ বা ১০০+ যেকোনো সংখ্যা লিখুন",
            )
            col_c, col_d = st.columns(2)
            sb_duration = col_c.text_input(
                "সময়",
                value="",
                placeholder="যেমন: ৩০ মিনিট",
            )
            sb_cols = col_d.selectbox(
                "কলাম লেআউট",
                options=[3, 2, 1],
                index=0,
                format_func=lambda c: f"{to_bn_num(c)} কলাম",
            )

            chapter_options = ["নিচের ঘরে অধ্যায়/পৃষ্ঠা লিখব"]
            for ch in detected_pdf_chapters:
                ct = f" — {ch['title']}" if ch.get("title") else ""
                chapter_options.append(
                    f"{ch['label']}{ct} (পৃষ্ঠা {ch['start_page']}–{ch['end_page']})"
                )

            sb_selected_ch = st.selectbox(
                "শনাক্তকৃত অধ্যায় বাছাই (ঐচ্ছিক)",
                options=chapter_options,
            )
            sb_custom_target = st.text_input(
                "অধ্যায়ের নাম বা পৃষ্ঠা নম্বর",
                value="",
                placeholder="যেমন: দ্বিতীয় অধ্যায় বা পৃষ্ঠা ৪৫-৬০",
            )
            sb_output_mode = st.radio(
                "আউটপুট ফরম্যাট",
                options=[
                    "শুধু Word প্রশ্নপত্র (.docx)",
                    "Word (.docx) + StudyRoom Excel (.xlsx)",
                ],
                index=0,
            )
            generate_clicked = st.form_submit_button(
                "✨ প্রশ্নপত্র তৈরি করুন",
                type="primary",
                use_container_width=True,
            )

        if generate_clicked:
            final_school = sb_school.strip() or "StudyRoom Model School"
            final_subject = sb_subject.strip() or "বহুনির্বাচনি অভীক্ষা"
            final_code = sb_code.strip() or "১১০"
            q_total_int = int(sb_q_count)
            q_bn = to_bn_num(q_total_int)
            final_duration = sb_duration.strip() or f"{q_bn} মিনিট"

            target_part = sb_custom_target.strip()
            if not target_part and sb_selected_ch != "নিচের ঘরে অধ্যায়/পৃষ্ঠা লিখব":
                target_part = sb_selected_ch
            if not target_part:
                target_part = "প্রথম অধ্যায়"

            col_bn = to_bn_num(int(sb_cols))
            also_excel = "Excel" in sb_output_mode
            excel_clause = (
                " পাশাপাশি একই প্রশ্নগুলো দিয়ে StudyRoom প্রশ্নব্যাংক ফরম্যাটে "
                "('Questions' ও 'Groups' শিটসহ) export_to_excel টুল দিয়ে একটি Excel (.xlsx) ফাইলও তৈরি করবে।"
                if also_excel
                else ""
            )

            batch_clause = (
                f" যেহেতু মোট প্রশ্ন সংখ্যা {q_total_int}টি (১৫-এর বেশি), তাই আউটপুট কেটে যাওয়া রোধ করতে "
                f"সর্বোচ্চ ১৫টি করে ব্যাচে প্রশ্ন তৈরি করবে: প্রথম ব্যাচে append_mode=False এবং পরবর্তী ব্যাচগুলোতে "
                f"একই filename দিয়ে append_mode=True চালাবে যতক্ষণ না পুরো {q_total_int}টি প্রশ্ন সম্পন্ন হয়।"
                if q_total_int > 15
                else " একবারেই সবগুলো প্রশ্ন append_mode=False দিয়ে তৈরি করবে।"
            )

            _use_grounded = bool(_find_pdf_doc("")) and not any(
                k in final_subject for k in ("গণিত", "পদার্থ", "রসায়ন", "জ্যামিতি", "Math", "Physics")
            )
            _chapters_arg = re.sub(r"\s+ও\s+|\s+এবং\s+|\s*[,;]\s*", "|", target_part)
            auto_prompt = (
                f"আপলোড করা বইয়ের **{target_part}** অংশটি পড়ে, "
                f"**{col_bn}-কলাম ({int(sb_cols)} column)** বোর্ড লেআউটে **{q_total_int}টি ({q_bn}টি)** "
                f"সম্পূর্ণ নতুন বহুনির্বাচনি প্রশ্ন তৈরি করো এবং `create_board_exam_paper` টুল "
                f"দিয়ে একটি Word (.docx) প্রশ্নপত্র বানাও (columns={int(sb_cols)}, full_marks='{q_bn}' দেবে)।\n\n"
                f"শর্তসমূহ:\n"
                f"১. প্রতিষ্ঠানের নাম: {final_school} | বিষয়: {final_subject} | "
                f"বিষয় কোড: {final_code} | সময়: {final_duration} | পূর্ণমান: {q_bn} | কলাম: {int(sb_cols)}।\n"
                f"২. প্রতিটি প্রশ্নে অবশ্যই পূর্ণাঙ্গ 'question_text' লিখবে এবং 'options' হবে "
                f"{{'ক': '...', 'খ': '...', 'গ': '...', 'ঘ': '...'}} (কোনো dict নেস্টিং নয়)।\n"
                f"৩. কোনো নমুনা ছবি আপলোড করা থাকলে কেবল সেটির ডিজাইন ও বিন্যাস অনুসরণ করবে—"
                f"পুরনো প্রশ্ন কপি করবে না; সবগুলো প্রশ্ন আমার বইয়ের '{target_part}' অংশ থেকেই তৈরি করবে।\n"
                f"৪. প্রশ্নের মধ্যে বহুপদী সমাপ্তিসূচক প্রশ্ন (i, ii, iii) ও উদ্দীপক ছক/সারণি রাখবে। বহুপদী প্রশ্নে অবশ্যই 'roman_statements' (i., ii., iii.) ও 'roman_prompt' ফিল্ড দেবে এবং অপশনে ১, ২, ৩ নয়, i, ii, iii লিখবে; কমপক্ষে ৫টি প্রশ্ন বহুপদী হবে। "
                f"যদি নির্বাচিত অধ্যায়ে চিত্র/ভেনচিত্র/তীরচিত্র/লেখচিত্র থাকে (যেমন সেট ও ফাংশনের ভেনচিত্র, তীরচিত্র বা গ্রাফ, জ্যামিতি, অর্থনীতির রেখাচিত্র, পদার্থবিজ্ঞানের বর্তনী/লেখচিত্র), "
                f"তবে **অবশ্যই কমপক্ষে ৪টি প্রশ্নে** 'stimulus_diagram_code'-এ নির্ভুল Python matplotlib কোড দেবে; আর অধ্যায়ে চিত্র না থাকলে চিত্র দেওয়ার দরকার নেই।\n"
                f"৫. সব গাণিতিক সূত্র, ভগ্নাংশ ও চিহ্ন অবশ্যই '$ ... $'-এর ভেতরে নির্ভুল LaTeX-এ লিখবে "
                f"(যেমন $\\frac{{\\sqrt{{3}}}}{{4}}a^2$, $2\\pi r$, $6\\sqrt{{3}}$—কখনোই root3 বা pi লিখবে না)।\n"
                f"৬. ১ থেকে {q_bn} পর্যন্ত কোনো প্রশ্ন বাদ না দিয়ে ক্রমানুসারে সাজাবে, "
                f"নিচে OMR বৃত্ত সারি রাখবে এবং শেষ পৃষ্ঠায় উত্তরমালা দেবে।{batch_clause}{excel_clause}"
            )
            if _use_grounded:
                auto_prompt = (
                    f"আপলোড করা বইয়ের নির্বাচিত অংশ থেকে `create_grounded_board_paper` টুলটি একবারই কল করে "
                    f"{q_total_int}টি ({q_bn}টি) বহুনির্বাচনি প্রশ্নের একটি Word (.docx) প্রশ্নপত্র বানাও।\n"
                    f"প্যারামিটার: filename='StudyRoom_Question_Paper', school_name='{final_school}', "
                    f"subject_name='{final_subject}', chapters='{_chapters_arg}', question_count={q_total_int}, "
                    f"subject_code='{final_code}', duration='{final_duration}', full_marks='{q_bn}', columns={int(sb_cols)}।\n"
                    f"নিজে কোনো প্রশ্ন লিখবে না এবং ব্যাচ করবে না। টুল যা ফেরত দেয় (টিকে যাওয়া প্রশ্নের সংখ্যা ও বাদ পড়া প্রশ্নের হিসাব) তা ব্যবহারকারীকে জানাবে।"
                )
            short_badge = (
                f"📝 ১-ক্লিক প্রশ্নপত্র ({col_bn} কলাম): **{final_school}** — "
                f"{target_part} ({q_bn}টি প্রশ্ন)"
            )
            st.session_state["target_q_total"] = q_total_int
            st.session_state["pending_sidebar_prompt"] = (
                auto_prompt,
                short_badge,
            )
            st.rerun()

    # --- StudyRoom প্রশ্নব্যাংক থেকে প্রশ্ন আনার প্যানেল ---
    st.divider()
    with st.expander("**🗄️ StudyRoom প্রশ্নব্যাংক থেকে প্রশ্ন আনুন**", expanded=False):
        if st.button("🔄 ব্যাংক তালিকা লোড করুন", key="sr_load_banks", use_container_width=True):
            _rows, _err = _sr_call({"resource": "banks", "limit": 50})
            if _rows is None:
                st.error(_err)
            else:
                st.session_state["sr_banks"] = _rows
                st.session_state.pop("sr_topics", None)
                st.session_state.pop("sr_questions", None)

        _banks = st.session_state.get("sr_banks") or []
        if _banks:
            _bank_titles = [str(b.get("title", "")) for b in _banks]
            _sel_bank = st.selectbox("ব্যাংক", _bank_titles, key="sr_bank_sel")
            _topic_q = st.text_input("টপিকের নাম (আংশিক)", key="sr_topic_q", placeholder="যেমন: অর্থনীতি")
            if st.button("🔎 টপিক খুঁজুন", key="sr_find_topics", use_container_width=True):
                _rows, _err = _sr_call_bank(
                    {"resource": "topics", "topic_name": _topic_q, "limit": 50}, _sel_bank
                )
                if _rows is None:
                    st.error(_err)
                elif not _rows:
                    st.warning("কোনো টপিক পাওয়া যায়নি।")
                else:
                    st.session_state["sr_topics"] = _rows
                    st.session_state.pop("sr_questions", None)

            _topics = st.session_state.get("sr_topics") or []
            if _topics:
                _labels = [f"{t.get('path') or t.get('title')} (#{t.get('id')})" for t in _topics]
                _sel_label = st.selectbox("টপিক", _labels, key="sr_topic_sel")
                _sel_topic = _topics[_labels.index(_sel_label)] if _sel_label in _labels else _topics[0]
                _kw = st.text_input("কীওয়ার্ড (ঐচ্ছিক)", key="sr_kw")
                _c1, _c2 = st.columns(2)
                _lim = _c1.number_input("প্রশ্ন সংখ্যা", min_value=1, max_value=50, value=20, key="sr_limit")
                _pg = _c2.number_input("পৃষ্ঠা", min_value=1, max_value=999, value=1, key="sr_page")
                if st.button("📥 প্রশ্ন আনুন", key="sr_fetch_q", type="primary", use_container_width=True):
                    _rows, _err = _sr_call_bank(
                        {
                            "resource": "questions",
                            "topic_id": _sel_topic.get("id"),
                            "keyword": _kw,
                            "limit": int(_lim),
                            "page": int(_pg),
                        },
                        _sel_bank,
                    )
                    if _rows is None:
                        st.error(_err)
                    elif not _rows:
                        st.warning("এই টপিকে কোনো প্রশ্ন পাওয়া যায়নি।")
                    else:
                        st.session_state["sr_questions"] = _rows
                        st.session_state["sr_questions_label"] = (
                            f"{_sel_bank} › {_sel_topic.get('path') or _sel_topic.get('title')}"
                        )

        _qs = st.session_state.get("sr_questions") or []
        if _qs:
            _qlabel = st.session_state.get("sr_questions_label", "StudyRoom")
            st.success(f"{len(_qs)}টি প্রশ্ন আনা হয়েছে")
            st.download_button(
                "📊 Excel ডাউনলোড করুন",
                data=_sr_questions_xlsx(_qs),
                file_name="StudyRoom_Questions.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                key="sr_dl_xlsx",
            )
            if st.button("💬 চ্যাটে দেখান", key="sr_show_chat", use_container_width=True):
                st.session_state.messages.append(
                    {"role": "user", "content": f"🗄️ StudyRoom প্রশ্নব্যাংক: {_qlabel} ({len(_qs)}টি প্রশ্ন)"}
                )
                st.session_state.messages.append(
                    {
                        "role": "assistant",
                        "content": _sr_format_questions(_qs),
                        "tools": [f"🗄️ StudyRoom প্রশ্নব্যাংক টুল: {len(_qs)}টি প্রশ্ন আনা হয়েছে"],
                    }
                )
                st.rerun()
            _task = st.text_input(
                "এই প্রশ্নগুলো দিয়ে এজেন্টকে কী করাবেন?",
                key="sr_task",
                placeholder="যেমন: এগুলোর ধাঁচে ১০টি নতুন প্রশ্ন বানাও",
            )
            if st.button("🤖 এজেন্টকে পাঠান", key="sr_send_agent", use_container_width=True):
                if _task.strip():
                    st.session_state["pending_sidebar_prompt"] = (
                        f"{_task.strip()}\n\nStudyRoom প্রশ্নব্যাংক থেকে আনা প্রশ্ন ({_qlabel}):\n"
                        f"{_sr_format_questions(_qs)[:9000]}",
                        f"🗄️ StudyRoom প্রশ্নব্যাংকের {len(_qs)}টি প্রশ্ন নিয়ে: {_task.strip()}",
                    )
                    st.rerun()
                else:
                    st.warning("আগে লিখুন এজেন্টকে কী করাতে চান।")

    # --- ১-ক্লিক "ব্যাচ OMR খাতা মূল্যায়ন" প্যানেল (২০–৪০+ শিক্ষার্থী) ---
    st.divider()
    with st.expander("**OMR মূল্যায়ন**", expanded=False):
        with st.form("batch_omr_eval_form"):
            omr_exam_title = st.text_input(
                "পরীক্ষার শিরোনাম",
                value="",
                placeholder="যেমন: ১০ম শ্রেণি গণিত মডেল টেস্ট",
            )
            col_omr1, col_omr2 = st.columns(2)
            omr_mark_q = col_omr1.number_input(
                "প্রতি প্রশ্নের মান", min_value=0.5, max_value=5.0, value=1.0, step=0.5
            )
            omr_neg_q = col_omr2.number_input(
                "ভুলে নেগেটিভ মার্ক", min_value=0.0, max_value=2.0, value=0.0, step=0.25
            )
            omr_manual_key = st.text_area(
                "সঠিক উত্তরমালা (ছবি না দিলে এখানে লিখুন)",
                value="",
                height=68,
                placeholder="উত্তরপত্রের ছবি আপলোড করলে এটি ফাঁকা রাখুন; নাহলে লিখুন: 1-ক, 2-খ, 3-গ...",
            )
            omr_eval_clicked = st.form_submit_button(
                "🔍 সব OMR খাতা যাচাই ও রেজাল্ট তৈরি",
                type="primary",
                use_container_width=True,
            )

        if omr_eval_clicked:
            title_clean = omr_exam_title.strip() or "মডেল টেস্ট OMR ফলাফল"
            key_clean = omr_manual_key.strip()
            omr_prompt = (
                f"আপলোড করা সব OMR খাতা এবং উত্তরপত্র মূল্যায়ন করতে `batch_evaluate_omr_sheets` টুলটি চালাও। "
                f"exam_title='{title_clean}', answer_key_text='{key_clean}', "
                f"negative_mark_per_wrong={float(omr_neg_q)}, marks_per_question={float(omr_mark_q)} দেবে।"
            )
            omr_badge = f"📊 ব্যাচ OMR মূল্যায়ন: **{title_clean}** (নেগেটিভ: {omr_neg_q})"
            st.session_state["pending_sidebar_prompt"] = (omr_prompt, omr_badge)
            st.rerun()

    st.divider()
    st.markdown('<div class="sr-sb-title">📱 হোয়াটসঅ্যাপ কন্টাক্টস</div>', unsafe_allow_html=True)
    saved_contacts = load_contacts()
    if saved_contacts:
        for cname, cphone in saved_contacts.items():
            st.write(f"• **{cname}**: `+{cphone}`")
    else:
        st.caption("এখনো কোনো নম্বর সেভ করা হয়নি।")

    st.divider()
    with st.expander("**🧠 এজেন্টের স্থায়ী মেমোরি**", expanded=False):
        for k, v in load_notes().items():
            st.markdown(f"**📌 {k}:** {v}")

    latest_xlsx = st.session_state.get("latest_xlsx")
    if latest_xlsx and os.path.exists(latest_xlsx):
        st.divider()
        xlsx_mime_sb = (
            "application/vnd.openxmlformats-officedocument"
            ".spreadsheetml.sheet"
        )
        with open(latest_xlsx, "rb") as f:
            st.download_button(
                label=f"📊 সর্বশেষ Excel: {latest_xlsx}",
                data=f.read(),
                file_name=latest_xlsx,
                mime=xlsx_mime_sb,
                key="sidebar_xlsx_dl",
                use_container_width=True,
            )

    latest_docx = st.session_state.get("latest_docx")
    if latest_docx and os.path.exists(latest_docx):
        st.divider()
        docx_mime = (
            "application/vnd.openxmlformats-officedocument"
            ".wordprocessingml.document"
        )
        with open(latest_docx, "rb") as f:
            st.download_button(
                label=f"📥 সর্বশেষ Word: {latest_docx}",
                data=f.read(),
                file_name=latest_docx,
                mime=docx_mime,
                key="sidebar_docx_dl",
                use_container_width=True,
            )

    st.divider()
    if st.button("🔄 নতুন সেশন শুরু করুন", use_container_width=True):
        st.session_state.messages = []
        st.session_state.uploaded_docs_list = []
        reset_keys = [
            "chat",
            "latest_image",
            "latest_website",
            "latest_xlsx",
            "latest_docx",
            "pending_sidebar_prompt",
            "active_exam_papers",
            "active_excel_sheets",
        ]
        for key in reset_keys:
            st.session_state.pop(key, None)
        st.rerun()

# --- মূল চ্যাট ইন্টারফেস ---
st.title("🤖 StudyRoom Agentic AI")
st.caption(
    "ভয়েস কমান্ড • ১-ক্লিক বোর্ড প্রশ্নপত্র (.docx) • অধ্যায়ভিত্তিক PDF রিডার • "
    "Excel • WhatsApp"
)

docx_mime_main = (
    "application/vnd.openxmlformats-officedocument"
    ".wordprocessingml.document"
)
xlsx_mime_main = (
    "application/vnd.openxmlformats-officedocument"
    ".spreadsheetml.sheet"
)

for idx, msg in enumerate(st.session_state.messages):
    with st.chat_message(msg["role"]):
        for t in msg.get("tools", []):
            st.info(t)
        if msg.get("whatsapp"):
            render_whatsapp_cards(msg["whatsapp"])
        if msg.get("videos"):
            render_video_players(msg["videos"], autoplay=False)
        if msg.get("emails"):
            render_email_cards(msg["emails"])
        if msg.get("websites"):
            render_website_previews(msg["websites"], f"hist_{idx}")
        for img_path in msg.get("images", []):
            if os.path.exists(img_path):
                st.image(img_path, width=480)
        st.markdown(msg["content"])
        if msg.get("tts_bytes") and not msg.get("videos"):
            render_audio_player(msg["tts_bytes"], autoplay=False)
        for x_idx, xlsx_path in enumerate(msg.get("xlsx_files", [])):
            if os.path.exists(xlsx_path):
                with open(xlsx_path, "rb") as f:
                    st.download_button(
                        label=f"📊 Excel ফাইল ডাউনলোড করুন ({xlsx_path})",
                        data=f.read(),
                        file_name=xlsx_path,
                        mime=xlsx_mime_main,
                        type="primary",
                        key=f"chat_xlsx_{idx}_{x_idx}_{xlsx_path}",
                    )
        for d_idx, doc_path in enumerate(msg.get("docx_files", [])):
            if os.path.exists(doc_path):
                with open(doc_path, "rb") as f:
                    st.download_button(
                        label=f"📥 Word প্রশ্নপত্র ডাউনলোড করুন ({doc_path})",
                        data=f.read(),
                        file_name=doc_path,
                        mime=docx_mime_main,
                        type="primary",
                        key=f"chat_dl_{idx}_{d_idx}_{doc_path}",
                    )

# --- সাইডবার ১-ক্লিক ফরম থেকে আসা অনুরোধ প্রসেস করা ---
pending_form_req = st.session_state.pop("pending_sidebar_prompt", None)
if pending_form_req:
    p_prompt, p_label = pending_form_req
    run_agent_turn(p_prompt, p_label)

# --- নিচের মাঝ বরাবর ছোট একক পিল বার ---
chat_params = inspect.signature(st.chat_input).parameters
input_kwargs = {"placeholder": "StudyRoom Agent-কে জিজ্ঞাসা করুন..."}
if "accept_file" in chat_params:
    input_kwargs["accept_file"] = "multiple"
    input_kwargs["file_type"] = [
        "pdf",
        "docx",
        "png",
        "jpg",
        "jpeg",
        "webp",
        "xlsx",
    ]
if "accept_audio" in chat_params:
    input_kwargs["accept_audio"] = True

submission = st.chat_input(**input_kwargs)

if submission:
    if isinstance(submission, str):
        user_text = submission.strip()
        attached_files = []
        recorded_audio = None
    else:
        user_text = (getattr(submission, "text", "") or "").strip()
        attached_files = getattr(submission, "files", None) or []
        recorded_audio = getattr(submission, "audio", None)

    if attached_files:
        newly_loaded = []
        for up_file in attached_files:
            with st.spinner(f"'{up_file.name}' ইনডেক্স ও প্রসেস হচ্ছে..."):
                doc_entry = process_uploaded_file(
                    up_file, st.session_state.client
                )
                existing = [
                    d
                    for d in st.session_state.uploaded_docs_list
                    if d["name"] != up_file.name
                ]
                existing.append(doc_entry)
                st.session_state.uploaded_docs_list = existing
                ch_count = len(doc_entry.get("chapters") or [])
                ch_note = f" — {ch_count}টি অধ্যায় শনাক্ত" if ch_count else ""
                newly_loaded.append(
                    f"**{up_file.name}** ({doc_entry['mode']}{ch_note})"
                )

        if not user_text and not recorded_audio:
            joined = "\n".join(f"• {x}" for x in newly_loaded)
            info_msg = (
                f"📎 নিচের ফাইলগুলো লোড হয়েছে:\n{joined}\n\n"
                "এখন বাম পাশের সাইডবারের **'📝 ১-ক্লিক বোর্ড প্রশ্নপত্র তৈরি'** ফরমে "
                "অধ্যায় ও প্রতিষ্ঠানের নাম দিয়ে বাটনে ক্লিক করুন, অথবা নিচে লিখে/বলে নির্দেশ দিন।"
            )
            st.session_state.messages.append(
                {"role": "assistant", "content": info_msg}
            )
            st.rerun()

    if recorded_audio is not None:
        audio_bytes = recorded_audio.getvalue()
        if audio_bytes:
            voice_instruction = (
                "ব্যবহারকারীর এই অডিও নির্দেশনাটি শোনো এবং সরাসরি সে অনুযায়ী "
                "কাজ করো বা উত্তর দাও। তুমি কী শুনেছ তা পুনরাবৃত্তি করবে না। "
                "মডেল প্রশ্ন বা টেস্ট পেপার Word (.docx) ফাইলে বানাতে বললে "
                "অবশ্যই 'create_board_exam_paper' চালাবে (কখনোই HTML ট্যাগ লিখবে না)। "
                "অধ্যায় পড়তে বললে 'read_pdf_chapter', Excel বানাতে বললে 'export_to_excel' চালাবে।"
            )
            if user_text:
                voice_instruction += f"\nসাথে লিখিত বার্তা: {user_text}"
            voice_payload = [
                types.Part.from_bytes(
                    data=audio_bytes,
                    mime_type=recorded_audio.type or "audio/wav",
                ),
                voice_instruction,
            ]
            label_text = (
                f"🎙️ {user_text}".strip()
                if user_text
                else "🎙️ *[ভয়েস নির্দেশনা]*"
            )
            run_agent_turn(voice_payload, label_text)

    elif user_text:
        if is_read_aloud_command(user_text):
            handle_direct_read_aloud(user_text)
        else:
            run_agent_turn(user_text, user_text)
