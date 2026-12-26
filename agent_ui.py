import asyncio
import concurrent.futures
from datetime import datetime
from email.message import EmailMessage
import inspect
import io
import json
import math
import hashlib
import random
from PIL import Image
import os
import re
import smtplib
import tempfile
import time
import unicodedata
import hmac
import urllib.error
import urllib.parse
import urllib.request
import http.cookiejar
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

    /* সাইডবার কমপ্যাক্ট লিস্ট লেআউট: আলাদা বক্স ছাড়াই নিচে নিচে ড্রপডাউন এরোসহ সাজানো */
    [data-testid="stSidebar"] [data-testid="stVerticalBlock"] {
        gap: 0.22rem !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] {
        border: none !important;
        border-bottom: 1px solid #F1E9F7 !important;
        border-radius: 0 !important;
        background-color: transparent !important;
        margin: 0 !important;
        padding: 0 !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] details {
        border: none !important;
        background-color: transparent !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] summary {
        background-color: transparent !important;
        border-radius: 6px !important;
        padding: 5px 6px !important;
        min-height: 0 !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] summary:hover {
        background-color: #F6EBFD !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] summary p,
    [data-testid="stSidebar"] [data-testid="stExpander"] summary strong {
        font-size: 0.85rem !important;
        font-weight: 700 !important;
        color: #3B1740 !important;
    }
    [data-testid="stSidebar"] [data-testid="stExpander"] [data-testid="stExpanderDetails"] {
        padding: 6px 4px 8px 4px !important;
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
DRIVE_BOOKS_FILE = "drive_books.json"
FALLBACK_MODELS = [
    "gemini-3.5-flash",
    "gemini-3.1-flash",
    "gemini-3.1-flash-lite",
    "gemini-2.5-flash",
    "gemini-2.0-flash",
    "gemini-flash-latest",
    "gemini-2.5-flash-lite",
]
load_dotenv()


def _discover_available_models(client) -> list[str]:
    """API Key-তে বর্তমানে সচল ও generateContent সমর্থিত Gemini Flash মডেলগুলো স্বয়ংক্রিয়ভাবে খুঁজে বের করে।
    omni/অডিও/ইমেজ মডেল বাদ দিয়ে পূর্ণাঙ্গ Flash মডেলকে সর্বদা Flash-Lite-এর আগে অগ্রাধিকার দেয়।
    """
    blocked_tokens = (
        "omni", "tts", "image", "audio", "embedding", "embed", "aqa", "imagen", "veo",
        "learnlm", "gemma", "robotics", "computer-use", "deep-research", "live", "native-audio",
    )
    preferred_order = [
        "gemini-3.5-flash",
        "gemini-3.1-flash",
        "gemini-3-flash-preview",
        "gemini-2.5-flash",
        "gemini-2.0-flash",
        "gemini-flash-latest",
        "gemini-3.1-flash-lite",
        "gemini-2.5-flash-lite",
        "gemini-2.0-flash-lite",
        "gemini-flash-lite-latest",
    ]
    found_names: list[str] = []
    try:
        for m in client.models.list():
            raw_name = getattr(m, "name", "") or ""
            short_name = raw_name.removeprefix("models/").strip()
            low = short_name.lower()
            if not low.startswith("gemini-"):
                continue
            if any(bt in low for bt in blocked_tokens):
                continue
            actions = getattr(m, "supported_actions", None) or getattr(m, "supported_generation_methods", None)
            if actions and not any("generatecontent" in str(a).lower() for a in actions):
                continue
            if short_name not in found_names:
                found_names.append(short_name)
    except Exception:
        return list(FALLBACK_MODELS)

    if not found_names:
        return list(FALLBACK_MODELS)

    ordered: list[str] = []
    for p in preferred_order:
        if p in found_names and p not in ordered:
            ordered.append(p)
    # তালিকায় থাকা অন্য পূর্ণাঙ্গ flash মডেল আগে এবং flash-lite পরে যোগ করা
    for fn in found_names:
        low_fn = fn.lower()
        if "flash" in low_fn and "lite" not in low_fn and fn not in ordered:
            ordered.append(fn)
    for fn in found_names:
        if "flash" in fn.lower() and fn not in ordered:
            ordered.append(fn)
    # একেবারে শেষ ব্যাকআপ হিসেবে pro মডেল যোগ করা
    for fn in found_names:
        if "pro" in fn.lower() and fn not in ordered:
            ordered.append(fn)
    return ordered[:8] if ordered else list(FALLBACK_MODELS)


def _evict_404_model(bad_model: str) -> None:
    """যে মডেল একবার 404 (NOT_FOUND) দেবে সেটিকে সেশন ক্যাশ থেকে স্থায়ীভাবে বাদ দেয়,
    যাতে পরবর্তী অনুরোধে আর 404 ফলব্যাক না ঘটে।
    """
    if not bad_model:
        return
    cached = st.session_state.get("available_models")
    if isinstance(cached, list) and bad_model in cached and len(cached) > 1:
        updated = [m for m in cached if m != bad_model]
        st.session_state["available_models"] = updated
        if st.session_state.get("active_model_name") == bad_model:
            st.session_state["active_model_name"] = updated[0]


def _deprioritize_429_model(quota_model: str) -> None:
    """যে মডেলে 429 (কোটা শেষ) আসবে সেটিকে সেশন তালিকার একদম শেষে পাঠিয়ে দেয়,
    যাতে পরের ধাপে সরাসরি সচল মডেল ব্যবহৃত হয়।
    """
    if not quota_model:
        return
    cached = st.session_state.get("available_models")
    if isinstance(cached, list) and quota_model in cached and len(cached) > 1:
        updated = [m for m in cached if m != quota_model] + [quota_model]
        st.session_state["available_models"] = updated
        if st.session_state.get("active_model_name") == quota_model:
            st.session_state["active_model_name"] = updated[0]


def _get_fallback_models(client=None) -> list[str]:
    """সেশনের জন্য অটো-ডিটেক্টেড সচল মডেলের তালিকা রিটার্ন করে।"""
    cached = st.session_state.get("available_models")
    if isinstance(cached, list) and cached:
        return cached
    cl = client or st.session_state.get("client")
    if cl is not None:
        discovered = _discover_available_models(cl)
        st.session_state["available_models"] = discovered
        return discovered
    return list(FALLBACK_MODELS)


def _generate_content_with_fallback(client, contents, config=None):
    """প্রাথমিক মডেলে 503/429/404 ত্রুটি এলে স্বয়ংক্রিয়ভাবে সচল ব্যাকআপ মডেলে অনুরোধ সম্পন্ন করে।"""
    last_err = None
    models_to_try = list(_get_fallback_models(client))
    for m_idx, m_name in enumerate(models_to_try):
        for attempt in range(1, 3):
            try:
                return client.models.generate_content(
                    model=m_name,
                    contents=contents,
                    config=config,
                )
            except errors.ServerError as e:
                last_err = e
                if attempt < 2:
                    time.sleep(1.0)
            except errors.ClientError as e:
                last_err = e
                err_s = str(e)
                if "404" in err_s or "NOT_FOUND" in err_s:
                    _evict_404_model(m_name)
                    break
                if "429" in err_s or "RESOURCE_EXHAUSTED" in err_s:
                    _deprioritize_429_model(m_name)
                    break
                if "400" in err_s or "INVALID_ARGUMENT" in err_s:
                    break  # পরের ব্যাকআপ মডেলে যাও
                raise
    if last_err:
        raise last_err
    raise RuntimeError("No fallback model succeeded.")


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


def load_drive_books() -> dict:
    """স্থায়ী Google Drive PDF বই লাইব্রেরি (drive_books.json ও Streamlit Secrets থেকে) লোড করে।"""
    books: dict = {}
    # Streamlit Cloud রিবুট হলেও যেন Secrets-এ রাখা বই স্থায়ী থাকে
    raw_sec = get_secret("DRIVE_BOOKS_JSON")
    if raw_sec:
        try:
            sec_data = json.loads(raw_sec)
            if isinstance(sec_data, dict):
                books.update(sec_data)
        except Exception:
            pass
    if os.path.exists(DRIVE_BOOKS_FILE):
        try:
            with open(DRIVE_BOOKS_FILE, "r", encoding="utf-8") as f:
                local_data = json.load(f)
            if isinstance(local_data, dict):
                books.update(local_data)
        except Exception:
            pass
    return books


def save_drive_books(books: dict):
    with open(DRIVE_BOOKS_FILE, "w", encoding="utf-8") as f:
        json.dump(books, f, ensure_ascii=False, indent=2)


def _extract_gdrive_file_id(url: str) -> str | None:
    """যেকোনো Google Drive শেয়ার লিংক থেকে File ID বের করে।"""
    u = (url or "").strip()
    patterns = [
        r"/file/d/([a-zA-Z0-9_-]{15,})",
        r"[?&]id=([a-zA-Z0-9_-]{15,})",
        r"/d/([a-zA-Z0-9_-]{15,})",
    ]
    for pat in patterns:
        m = re.search(pat, u)
        if m:
            return m.group(1)
    if re.fullmatch(r"[a-zA-Z0-9_-]{20,50}", u):
        return u
    return None


def _download_pdf_from_url(url: str) -> tuple[bytes | None, str]:
    """Google Drive শেয়ার লিংক বা সরাসরি PDF URL থেকে PDF ফাইল ডাউনলোড করে।"""
    clean_url = (url or "").strip()
    if not clean_url:
        return None, "অনুগ্রহ করে একটি বৈধ Google Drive লিংক দিন।"

    file_id = _extract_gdrive_file_id(clean_url)
    candidate_urls = []
    if file_id:
        # বড় ফাইলের (Virus scan warning) ক্ষেত্রে usercontent confirm=t সরাসরি PDF দেয়
        candidate_urls.append(
            f"https://drive.usercontent.google.com/download?id={file_id}&export=download&confirm=t"
        )
        candidate_urls.append(
            f"https://drive.google.com/uc?export=download&id={file_id}&confirm=t"
        )
    else:
        candidate_urls.append(clean_url)

    cj = http.cookiejar.CookieJar()
    opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
    opener.addheaders = [
        (
            "User-Agent",
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
        )
    ]

    last_err = ""
    for dl_url in candidate_urls:
        try:
            with opener.open(dl_url, timeout=45) as resp:
                data = resp.read()
            if data and data[:4] == b"%PDF":
                return data, "OK"

            # যদি HTML কনফার্মেশন পেজ আসে, তবে confirm টোকেন খুঁজে আবার ডাউনলোড চেষ্টা করা
            if data and file_id:
                html_txt = data[:12000].decode("utf-8", errors="ignore")
                m_tok = re.search(r'name="confirm"\s+value="([^"]+)"', html_txt)
                m_uuid = re.search(r'name="uuid"\s+value="([^"]+)"', html_txt)
                if m_tok:
                    extra = f"&uuid={m_uuid.group(1)}" if m_uuid else ""
                    retry_url = (
                        f"https://drive.usercontent.google.com/download?id={file_id}"
                        f"&export=download&confirm={m_tok.group(1)}{extra}"
                    )
                    with opener.open(retry_url, timeout=45) as resp2:
                        data2 = resp2.read()
                    if data2 and data2[:4] == b"%PDF":
                        return data2, "OK"
        except Exception as e:
            last_err = str(e)

    err_detail = f" ({last_err})" if last_err else ""
    return (
        None,
        "PDF ডাউনলোড করা যায়নি। Google Drive ফাইলটির Share সেটিংস "
        "'Anyone with the link (Viewer)' করা আছে কি না এবং এটি একটি PDF ফাইল কি না যাচাই করুন"
        + err_detail,
    )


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

    # প্রতিটি পৃষ্ঠার উপরে চলমান শিরোনাম (running header) থাকলে শেষ পৃষ্ঠাকে নয়,
    # বরং শেষ ধারাবাহিক ব্লকের *প্রথম* পৃষ্ঠাকে অধ্যায়ের শুরু ধরা হয় (সূচিপত্রের পৃষ্ঠা এড়িয়ে)
    hits_by_ch: dict[int, dict[int, str]] = {}
    for hit in raw_hits:
        hits_by_ch.setdefault(hit["chapter_num"], {}).setdefault(hit["page"], hit["title"])

    by_chapter: dict[int, dict] = {}
    for cnum, page_map in hits_by_ch.items():
        pages_sorted = sorted(page_map)
        run_start = prev_pg = pages_sorted[0]
        for pg in pages_sorted[1:]:
            if pg - prev_pg > 2:
                run_start = pg
            prev_pg = pg
        by_chapter[cnum] = {
            "chapter_num": cnum,
            "label": BN_ORDINAL_NAMES.get(cnum, f"অধ্যায় {cnum}"),
            "title": page_map[run_start],
            "start_page": run_start,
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
        scan_limit = min(14, total_pages)
        for idx in range(scan_limit):
            writer.add_page(reader.pages[idx])
        buf = io.BytesIO()
        writer.write(buf)
        toc_bytes = buf.getvalue()

        prompt = (
            f"এই PDF অংশে বইয়ের প্রথম ১ থেকে {scan_limit} নং PDF পৃষ্ঠা দেওয়া আছে। "
            "১) প্রথমে দেখো বইয়ের প্রচ্ছদ, ভূমিকা ও সূচিপত্র বাদ দিয়ে 'প্রথম অধ্যায়' প্রকৃতপক্ষে কত নম্বর PDF পৃষ্ঠা থেকে শুরু হয়েছে "
            "(যেমন সূচিপত্রে বইয়ের পৃষ্ঠা ১ লেখা থাকলেও PDF-এ সেটি ৯ বা ১০ নং পৃষ্ঠায় হতে পারে)। "
            "২) প্রতিটি অধ্যায়ের ক্রম নম্বর (chapter_num: 1, 2, 3...), অধ্যায়ের শিরোনাম (title) "
            "এবং PDF-এর প্রকৃত পৃষ্ঠা নম্বর (start_page = বইয়ের পৃষ্ঠা + অফসেট) "
            "নিচের JSON ফরম্যাটে রিটার্ন করো (অন্য কোনো লেখা লিখবে না): "
            '[{"chapter_num": 1, "title": "অধ্যায়ের নাম", "start_page": 9}]'
        )
        part = types.Part.from_bytes(
            data=toc_bytes, mime_type="application/pdf"
        )
        res = _generate_content_with_fallback(
            client,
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
            model=_get_fallback_models(client)[0],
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
    try:
        part = types.Part.from_bytes(data=file_bytes, mime_type=mime_type)
        res = _generate_content_with_fallback(
            client,
            contents=[part, prompt_text],
            config=types.GenerateContentConfig(temperature=0.1),
        )
        return (res.text or "").strip()[:45000], "Vision OCR"
    except errors.ServerError:
        return "", "সার্ভার ব্যস্ত থাকায় OCR ব্যর্থ হয়েছে"
    except Exception as e:
        return "", f"ত্রুটি: {str(e)}"
    return "", "OCR ব্যর্থ হয়েছে"


_EN_COMMON_WORDS = {
    "the", "and", "is", "of", "in", "to", "for", "with", "that", "are",
    "from", "this", "chapter", "page", "figure", "table", "question", "answer",
}


def _is_readable_unicode_text(text: str) -> bool:
    """PDF থেকে এক্সট্র্যাক্ট করা লেখা আসল ইউনিকোড বাংলা বা বৈধ ইংরেজি কি না যাচাই করে।
    NCTB-এর বিজয় (Bijoy/ANSI) এনকোডেড ভাঙা টেক্সট (যেমন cÖ_g Aa¨vq, Lv`¨) শনাক্ত করে False দেয়,
    যাতে সিস্টেম সরাসরি Gemini Vision OCR দিয়ে নির্ভুলভাবে অধ্যায়টি পড়ে নেয়।
    """
    t = unicodedata.normalize("NFC", (text or "").strip())
    if len(t) < 25:
        return False

    bn_chars = len(re.findall(r"[\u0980-\u09FF]", t))
    # বিজয়/ANSI ফন্টের সাধারণ ভাঙা চিহ্নসমূহ
    garbled_chars = len(re.findall(r"[¡-ÿ†‡•…‰‹›™šœžŸ¨©ª«¬®¯°±²³´µ¶·¸¹º»¼½¾¿À-ÖØ-öø-ÿ]", t))

    if garbled_chars >= 4 and bn_chars < (garbled_chars * 2):
        return False

    if bn_chars >= 15:
        return True

    # ইংরেজি পাঠ্যবই হলে সাধারণ ইংরেজি শব্দ থাকবে
    en_words = re.findall(r"\b[a-zA-Z]{2,}\b", t.lower())
    common_hits = sum(1 for w in en_words if w in _EN_COMMON_WORDS)
    if common_hits >= 3 and garbled_chars == 0:
        return True

    return False


def process_pdf_bytes(file_bytes: bytes, name: str, client) -> dict:
    """PDF ফাইল বাইটস থেকে পৃষ্ঠা ও অধ্যায় সূচি ইনডেক্স করে (লোকাল আপলোড ও Google Drive উভয়ের জন্য)।"""
    reader = PdfReader(io.BytesIO(file_bytes))
    total_pages = len(reader.pages)
    pages_list = []
    readable_pages = 0

    for page in reader.pages:
        p_txt = unicodedata.normalize(
            "NFC", (page.extract_text() or "").strip()
        )
        if _is_readable_unicode_text(p_txt):
            pages_list.append(p_txt)
            readable_pages += 1
        else:
            # বিজয়/ভাঙা টেক্সট হলে খালি রাখা যাতে Vision OCR দিয়ে আসল বাংলা পড়া হয়
            pages_list.append("")

    min_readable = 1 if total_pages <= 3 else max(2, min(5, total_pages // 10))
    if readable_pages >= min_readable:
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
        mode_label = f"বিজয়/স্ক্যানড PDF (Vision OCR) • {total_pages} পৃষ্ঠা{ch_info}"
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


def process_uploaded_file(uploaded_file, client) -> dict:
    """২০০-৩০০ পৃষ্ঠার PDF বই, ছবি (raw imageসহ), Word ও Excel লোড করে।"""
    file_bytes = uploaded_file.read()
    name = uploaded_file.name
    lower_name = name.lower()
    text_parts = []

    if lower_name.endswith(".pdf"):
        return process_pdf_bytes(file_bytes, name, client)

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
    if st.session_state.get("_sr_direct"):
        return None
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
    """JSON পার্সিংয়ের সময় একক বা দ্বৈত ব্যাকস্ল্যাশের কারণে নষ্ট হওয়া LaTeX কমান্ড পুনরুদ্ধার করে।"""
    if not text:
        return ""
    t = str(text)
    t = t.replace("\x0crac", "\\frac")
    t = t.replace("\x08eta", "\\beta")
    t = re.sub(r"\t(imes|heta|riangle|ext|au)", r"\\t\1", t)
    t = re.sub(r"\r(ight|ho)", r"\\r\1", t)
    # ডাবল ব্যাকস্ল্যাশ (যেমন \\lambda, \\frac, \\times) একক ব্যাকস্ল্যাশে নামানো যাতে OMML-এ কাঁচা \ না আসে
    t = re.sub(
        r"\\\\+(frac|dfrac|tfrac|sqrt|lambda|pi|theta|alpha|beta|gamma|delta|Delta|omega|Omega|sigma|mu|rho|tau|times|div|pm|leq|geq|neq|approx|infty|cdot|sum|int|vec|dot|hat|bar|overline|left|right|text|mathrm|mathbb|ce|rightarrow|leftarrow|angle|triangle|circ|degree)",
        r"\\\1",
        t,
    )
    # \lambdaf বা \pif এর মতো জোড়া লাগা গ্রিক কমান্ড আলাদা করা
    t = re.sub(r"\\(lambda|theta|alpha|beta|gamma|delta|omega|sigma|rho|pi)([a-zA-Z])", r"\\\1 \2", t)
    # ইউনিকোড গ্রিক অক্ষরের আগে অপ্রয়োজনীয় ব্যাকস্ল্যাশ (যেমন \λ, \π) সরানো
    t = re.sub(r"\\+([λπθαβγδΔωΩσμρτ])", r"\1", t)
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
    t = t.replace("অনুপwn", "অনুপাতে").replace("পণিক", "পৌনঃপুনিক").replace("নিঃসংগত সেট", "নিশ্ছেদ সেট").replace("kণা", "কণা").replace("ঝिल्ली", "ঝিল্লি").replace("िल्ली", "িল্লি").replace("লিউکوপ্লাস্ট", "লিউকোপ্লাস্ট").replace("کو", "কো").replace("নাল বা ঢাল", "ঢাল")
    t = t.replace("অপরাপর থাকে", "অপরিবর্তিত থাকে").replace("অপরাপর", "অপরিবর্তিত")
    t = t.replace("চার尔স", "চার্লস").replace("尔", "্ল")
    # লাইট মডেলের অবাঞ্ছিত চীনা/হিন্দি/রুশ/আরবি অক্ষর ঢুকে পড়লে স্বয়ংক্রিয়ভাবে পরিষ্কার করা
    # (সতর্কতা: \u0964 '।' এবং \u0965 '॥' বাংলা দাঁড়ি হিসেবে ব্যবহৃত হয়, তাই সেগুলো অক্ষত রাখা হলো)
    t = re.sub(r"[\u4e00-\u9fff\u0400-\u04ff\u0900-\u0963\u0966-\u097f\u0600-\u06ff]+", "", t)
    # পদার্থবিজ্ঞানের ভাঙা একক, সূচক ও পরিভাষা সংশোধন (Unicode ²/³-এর পরে \b ব্যর্থ হয় তাই negative lookahead ব্যবহার)
    t = re.sub(r"([0-9০-৯]+(?:\.[0-9০-৯]+)?)\s*kg\s*/?\s*m\s*(?:[³3]|\^-?3|⁻³)(?![0-9০-৯a-zA-Z])", r"\1 kg/m³", t)
    t = re.sub(r"([0-9০-৯]+(?:\.[0-9০-৯]+)?)\s*g\s*/?\s*cm\s*(?:[³3]|\^-?3|⁻³)(?![0-9০-৯a-zA-Z])", r"\1 g/cm³", t)
    t = re.sub(r"([0-9০-৯]+(?:\.[0-9০-৯]+)?)\s*ms(?:\^-1|-1|⁻¹)(?![0-9০-৯a-zA-Z])", r"\1 m/s", t)
    # 'সময় ১০ ms' বা 'পর্যায়কাল ২০ ms' ছাড়া সংখ্যা + ms হলে তা বেগের ভাঙা একক (m/s) হিসেবে সংশোধন
    def _fix_ms_unit(m):
        prefix_ctx = t[max(0, m.start() - 18) : m.start()]
        if re.search(r"(?:সময়|পর্যায়কাল|কাল)\s*$", prefix_ctx):
            return m.group(0)
        return f"{m.group(1)} m/s"

    t = re.sub(r"([0-9০-৯]+(?:\.[0-9০-৯]+)?)\s*ms(?![a-zA-Z²³23])", _fix_ms_unit, t)
    t = re.sub(r"\bkg\s*ms\s*(?:[²2]|\^-?2|⁻²)(?![0-9০-৯a-zA-Z])", "kg m/s²", t)
    t = re.sub(r"\bkg\s*ms(?![a-zA-Z²³23])", "kg m/s", t)
    t = re.sub(r"([0-9০-৯]+(?:\.[0-9০-৯]+)?)\s*ms\s*(?:[²2]|\^-?2|⁻²)(?![0-9০-৯a-zA-Z])", r"\1 m/s²", t)
    t = re.sub(r"(?<![a-zA-Z])ms\s*(?:[²2]|\^-?2|⁻²)(?![0-9০-৯a-zA-Z])", "m/s²", t)
    t = re.sub(r"\bW\s*/?\s*m\s*(?:[²2]|\^-?2|⁻²)(?![0-9০-৯a-zA-Z])", "W/m²", t)
    t = re.sub(r"\bN\s*/?\s*m\s*(?:[²2]|\^-?2|⁻²)(?![0-9০-৯a-zA-Z])", "N/m²", t)
    t = re.sub(r"\bN\s*[·\.]\s*m\s*[²2](?![0-9০-৯a-zA-Z])", "N·m²", t)
    t = re.sub(r"\bm\s*/\s*s\s*[²2](?![0-9০-৯a-zA-Z])", "m/s²", t)
    t = re.sub(r"\b(cm|m)2(?![0-9০-৯a-zA-Z])", r"\1²", t)
    t = re.sub(r"\b(cm|m)3(?![0-9০-৯a-zA-Z])", r"\1³", t)
    # স্নেলের সূত্র, অর্থনীতির পরিভাষা, সাধারণ বানান ও ইংরেজি মিশ্রণ সংশোধন
    t = re.sub(r"সেলের\s+সূত্র", "স্নেলের সূত্র", t)
    t = t.replace("অঅর্জনযোগ্য", "অর্জনাতীত")
    t = t.replace("পরষ্পর", "পরস্পর")
    t = t.replace("উর্ধ্বমুখী", "ঊর্ধ্বমুখী")
    t = re.sub(r"বিকল্প\s+cost\b", "বিকল্প ব্যয়", t, flags=re.IGNORECASE)
    t = re.sub(r"\bopportunity\s+cost\b", "সুযোগ ব্যয়", t, flags=re.IGNORECASE)
    if "$" not in t:
        t = re.sub(r"\bsin\s*i\s*/?\s*sin\s*r\b", r"$\\frac{\\sin i}{\\sin r}$", t)
    # ভুলবশত বিশেষণ বা সংযোজক অব্যয়ের পর দাঁড়ি ('।') থাকলে তা পরিষ্কার করা
    t = re.sub(
        r"\b(উপরের|নিচের|প্রদত্ত|উক্ত|এই|সেই|ঐ|যেখানে|যখন|যদিও|যাতে|কারণ|যে|যিনি|যাঁর|যার|এবং|ও|কিন্তু|তবে)\s*।\s+",
        r"\1 ",
        t,
    )
    # বাংলায় দুটি বাক্যের মাঝে সমাপিকা ক্রিয়ার পর দাঁড়ি ('।') বাদ পড়লে স্বয়ংক্রিয়ভাবে দাঁড়ি বসানো
    t = re.sub(
        r"([\u0980-\u09FF]*(?:করেন|করেছেন|করলেন|করল|হয়|হয়|হয়েছে|হয়েছে|হলো|হল|গেল|গেলেন|নিয়েছেন|নিয়েছেন|কিনলেন|চান|থাকে|থাকেন|আছে|নেই|হচ্ছে|করছে|করছেন|ভুগছেন|দিলেন|কমিয়েছেন|কমিয়েছেন|বাড়িয়েছেন|বাড়িয়েছেন|পড়ল|পড়ল|পায়|পায়|যায়|যায়))\s+(তিনি\s+|জনাব\s+|উদ্দীপকের\s+|কলমটির\s+|বস্তুটির\s+|এটি\s+(?:কোন|অর্থনীতির)|উক্ত\s+)",
        r"\1। \2",
        t,
    )
    # সমীকরণে ছোট হাতের চলকের পর বাদ পড়া বর্গ চিহ্ন (যেমন v=f2λ -> v=f²λ, E=mc2 -> E=mc²) ঠিক করা
    t = re.sub(r"(?<![A-Za-z0-9])([fvuatsrxycm])2([a-zA-Zλπθ])", r"\1²\2", t)
    t = re.sub(r"([=+\-*/\(]\s*[fvuatsrxycm])2(?![0-9a-zA-Z])", r"\1²", t)
    # প্লবতা (Fb = Vρg) প্রশ্নে 'বস্তুর ঘনত্ব ρ' ভুল থাকলে 'তরলের ঘনত্ব ρ' করা
    if "প্লবতা" in t and re.search(r"বস্তুর\s+ঘনত্ব\s*(?:\$\\rho\$|ρ)", t):
        t = re.sub(r"বস্তুর\s+ঘনত্ব(\s*(?:\$\\rho\$|ρ))", r"তরলের ঘনত্ব\1", t)
    # ভাঙা LaTeX-এ ব্যাকস্ল্যাশবিহীন গ্রিক অক্ষর (যেমন \frac{rho}{hg}) ঠিক করা
    if "\\" in t or "$" in t:
        for g_sym in ("rho", "theta", "alpha", "beta", "gamma", "delta", "Delta", "omega", "Omega", "lambda", "sigma", "mu", "pi"):
            t = re.sub(rf"(?<!\\)(?<![A-Za-z]){g_sym}(?![A-Za-z])", rf"\\{g_sym}", t)
    # অসম্পূর্ণ বা বিজোড় '$' চিহ্ন থাকলে তা পরিষ্কার করা যাতে ভাঙা সূত্র না দেখায়
    if t.count("$") % 2 == 1 and "$$" not in t:
        t = t.replace("$", "")
    # ভাঙা বৈজ্ঞানিক সংখ্যা (যেমন 3\times108ms বা 1.013×105 N/m²) স্বয়ংক্রিয়ভাবে ঠিক করা
    t = re.sub(
        r"(?<!\$)\b(\d+(?:\.\d+)?)\s*(?:\\times|×|[xX])\s*10(-?\d{1,2})(?!\^)\s*(N/m²|N/m2|m/s²|m/s|ms-1|ms\^-1|ms|kg/m³|Pa|Hz|m|N|J)?",
        lambda m: f"${m.group(1)} \\times 10^{{{m.group(2)}}}$" + (
            " m/s" if (m.group(3) or "") in ("ms", "m/s", "ms-1", "ms^-1")
            else (" N/m²" if (m.group(3) or "") in ("N/m2", "N/m²") else (f" {m.group(3)}" if m.group(3) else ""))
        ),
        t,
    )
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
    t = t.replace("<=>", r" \rightleftharpoons ").replace("<->", r" \rightleftharpoons ")
    t = t.replace("->", r" \rightarrow ").replace("<-", r" \leftarrow ")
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

    # বৈজ্ঞানিক সংখ্যা যেমন 6.023x1023, 6.023 x 1023, 1.204×1024 -> 6.023 \times 10^{23}
    t = re.sub(r"(\d+(?:\.\d+)?)\s*[xX×]\s*10(\d{2}|-\d{1,2})\b", r"\1 \\times 10^{}", t)
    t = re.sub(r"(\d+(?:\.\d+)?)\s*[xX×]\s*10\^\{?(-?\d+)\}?", r"\1 \\times 10^{}", t)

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
    t = re.sub(r"\bin\s+(?=[RNZQ]\b)", r"\\in ", t)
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
        r"\d+(?:\.\d+)?\s*[xX×]\s*10(?:\^\{?-?\d+\}?|\d{2}|-\d{1,2})\b"
        r"|\b[A-Z]_[A-Za-z0-9]+\b"
        r"|\b(?:cuberoot|4throot|sqrt)\s*\([^\)]+\)"
        r"|\b(?:emptyset|empty|infinity|inf|plus-minus|union|cap|symmetric_diff)\b"
        r"|\{[^\}]+(?:\b(?:in|subset|intersect|union|cap|U|R|N|Z|Q)\b|[∈⊂∪∩ℝℕℤℚ\\leq\\geq])[^\}]*\}"
        r"|[A-Z]\s+(?:U|union|cap|intersect|subset|cross|times|symmetric_diff|\\setminus)\s+[A-Z]"
        r"|(?:[0-9]+\s+)?\broot\s*(?:\([^\)]+\)|\d+|[a-zA-Z])(?:\s*/\s*\d+)?(?:\s*[a-zA-Z0-9_\^]+)?"
        r"|(?:\([^\)]+\)|[a-zA-Z0-9_\^]+)\s*/\s*(?:\([^\)]+\)|[a-zA-Z0-9_\^]+)"
        r"|(?:[a-zA-Z0-9]+\s+)?(?:\\|\b)(?:pi|theta|alpha|beta|gamma|delta|omega|lambda|sigma|mu|rho)\b(?:\s*(?:[a-zA-Z0-9_\^\(\)\+\-\*/]|\\?(?:pi|theta|lambda|sin|cos|tan|cot)\b))*"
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
            # সাধারণ সংখ্যা + একক (যেমন 400 kg/m³, 340 m/s, 10 N/m²) যেন উল্লম্ব ভগ্নাংশে ভেঙে না যায়
            if re.fullmatch(r"\s*[0-9০-৯]+(?:\.[0-9০-৯]+)?\s*(?:kg/m[³3]|g/cm[³3]|m/s[²2]?|N/m[²2]?|J/s|J/kg|Hz|Pa|cm[²³23]?|m[²³23]?|kg|N|s|m|V|A|W|Ω)\s*", seg):
                result.append((False, seg))
                continue
            has_math = bool(
                re.search(
                    r"(\d+(?:\.\d+)?\s*[xX×]\s*10(?:\^\{?-?\d+\}?|\d{2}|-\d{1,2})\b|\\(?:frac|dfrac|sqrt|ce|xrightarrow|xleftarrow|pi|times|div|pm|sum|int|theta|alpha|beta|gamma|delta|Delta|omega|Omega|lambda|sigma|mu|angle|triangle|degree|circ|leq|geq|neq|overline|bar|vec|dot|ddot|mathbb|dots|ldots|cdots|emptyset|cap|cup|union|subset|setminus|in|infty|inf|symdiff)|\b(?:root|cuberoot|4throot|sqrt|emptyset|intersect|symmetric_diff|infinity|plus-minus|pi|theta|omega|lambda|sigma|H2O|H2SO4|HCl|HNO3|NaOH|NaCl|CO2|NH3|CH4|CaCO3)\b|[a-zA-Z0-9\)]\^[\-\+]?[0-9a-zA-Z\{\(]|[a-zA-Z0-9\)]_[0-9a-zA-Z\{\(]|\b[a-zA-Z][1-9]\b|[a-zA-Z0-9\)]\s*/\s*[a-zA-Z0-9\(]|->|<=>)",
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
    phys_keywords = ("বর্তনী", "রোধ", "তড়িৎ", "বিভব", "তরঙ্গ", "কম্পাঙ্ক", "বিস্তার", "বেগ-সময়", "সরণ-সময়", "ত্বরণ", "লেন্স", "দর্পণ", "প্রিজম", "ভেক্টর")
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

    # প্রশ্নে স্পষ্টভাবে চিত্র বা stimulus_diagram_code না থাকলে কখনোই স্বয়ংক্রিয়ভাবে অপ্রাসঙ্গিক চিত্র আঁকবে না
    if not has_explicit_fig:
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

            elif any(k in combined for k in ("বেগ-সময়", "বেগ-সময়", "সরণ-সময়", "সরণ-সময়", "সমত্বরণ", "মন্দন")):
                # কেবল গতি অধ্যায়ের স্পষ্ট উল্লেখ থাকলেই বেগ-সময় (v-t) লেখচিত্র আঁকা হবে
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
            else:
                plt.close("all")
                return False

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


def _is_preset_relevant(dtype: str, subject_name: str, combined_text: str) -> bool:
    """নির্বাচিত diagram_type-টি বিষয় ও প্রশ্নের সাথে আসলেই প্রাসঙ্গিক কি না যাচাই করে,
    যাতে জীববিজ্ঞান বা অপ্রাসঙ্গিক অধ্যায়ে ভুলবশত রসায়ন/পদার্থের চিত্র বসে না যায়।
    """
    subj = unicodedata.normalize("NFC", subject_name or "").lower()
    txt = unicodedata.normalize("NFC", combined_text or "").lower()

    bio_presets = (
        "five_kingdom", "mitochondria", "chloroplast", "nucleus", "plant_cell", "animal_cell",
        "mitosis_metaphase", "mitosis_anaphase", "cell_cycle", "atp_cycle",
        "digestive_system", "human_heart", "stomata", "alveolus", "nephron",
        "synovial_joint", "neuron", "ideal_flower", "dna_helix",
        "energy_pyramid", "recombinant_dna",
    )

    # জীববিজ্ঞানে কেবল জীববিজ্ঞানের প্রিসেট চিত্রই অনুমোদিত
    if any(k in subj for k in ("জীববিজ্ঞান", "biology")):
        return dtype in bio_presets

    # সাহিত্য/ইতিহাস/পৌরনীতিতে কোনো বিজ্ঞান প্রিসেট চিত্র বসানো যাবে না
    if any(k in subj for k in ("বাংলা", "ইতিহাস", "পৌরনীতি", "সমাজ")):
        return False

    # জীববিজ্ঞান ছাড়া অন্য বিষয়ে জীববিজ্ঞানের প্রিসেট চিত্র বসানো যাবে না
    if dtype in bio_presets:
        return False

    chem_state_presets = ("heating_curve", "heating_graph", "temp_time", "boiling_curve", "cooling_curve", "cooling_graph", "particle_states", "states_of_matter", "solid_liquid_gas")
    if dtype in chem_state_presets:
        # কেবল তাপমাত্রা, গলন, স্ফুটন, কণার বিন্যাস, অবস্থা পরিবর্তন বা লেখচিত্র প্রাসঙ্গিক হলেই রেন্ডার করবে
        if not any(k in txt for k in ("তাপ", "গলন", "স্ফুটন", "বরফ", "বাষ্প", "অবস্থা", "কণা", "লেখচিত্র", "চিত্র", "কঠিন", "তরল", "গ্যাস", "শীতল")):
            return False

    motion_presets = ("vt_graph", "velocity_time", "st_graph", "distance_time")
    if dtype in motion_presets:
        # গতি অধ্যায়ের শব্দ (বেগ, সরণ, ত্বরণ, মন্দন) ছাড়া অন্য অধ্যায়ে vt_graph/st_graph বসানো যাবে না
        if not any(k in txt for k in ("বেগ", "সরণ", "ত্বরণ", "মন্দন", "গতি", "অতিক্রান্ত দূরত্ব")):
            return False

    return True


def _render_preset_diagram(diagram_type: str, out_png: str, q: dict | None = None, subject_name: str = "") -> bool:
    """রসায়ন, পদার্থবিজ্ঞান, গণিত, পরিসংখ্যান ও অর্থনীতির জন্য রেডিমেড প্রিসেট চিত্র (diagram_type) আঁকে,
    যাতে মডেলকে JSON-এর ভেতরে বড় Python কোড না লিখেই নির্ভুল চিত্র যুক্ত করা যায়।
    """
    dtype = (diagram_type or "").strip().lower().replace("-", "_").replace(" ", "_")
    if not dtype:
        return False

    q = q or {}
    stim_body_only = unicodedata.normalize(
        "NFC",
        f"{q.get('stimulus_text', '')} {q.get('question_text', '')}",
    ).strip()
    clean_title_no_qno = re.sub(
        r"[০-৯0-9]+\s*(?:ও|থেকে|-|–)\s*[০-৯0-9]+\s*নং",
        "",
        unicodedata.normalize("NFC", q.get("stimulus_title", "")),
    )
    combined = f"{clean_title_no_qno} {stim_body_only}".strip()
    if not _is_preset_relevant(dtype, subject_name, combined):
        return False
    nums = _extract_en_numbers(stim_body_only if stim_body_only else combined)

    plt.close("all")
    fig, ax = plt.subplots(figsize=(2.6, 2.05), dpi=180)
    try:
        import numpy as np
        import matplotlib.patches as patches

        # === ১. রসায়ন (Chemistry) ===
        if dtype in ("heating_curve", "heating_graph", "temp_time", "boiling_curve"):
            # বরফ (-40°C) -> গলন (0°C) -> তরল -> স্ফুটন (100°C) -> বাষ্প
            t_pts = [0, 1.0, 2.2, 3.5, 4.7, 5.5]
            temp_pts = [-40, 0, 0, 100, 100, 135]
            ax.plot([0, 0, 5.8], [-55, -55, -55], color="#111827", lw=0)
            ax.axhline(0, color="#9CA3AF", ls=":", lw=0.8)
            ax.plot(t_pts, temp_pts, color="#DC2626", lw=1.8, marker="o", markersize=3)
            labels = [("A", 0.05, -46), ("B", 0.95, 8), ("C", 2.15, 8), ("D", 3.45, 108), ("E", 4.65, 108), ("F", 5.42, 138)]
            for lbl, lx, ly in labels:
                ax.text(lx, ly, lbl, fontsize=7.5, fontweight="bold", color="#1E3A8A")
            ax.text(1.55, -14, "0°C", ha="center", fontsize=7, fontweight="bold")
            ax.text(4.05, 86, "100°C", ha="center", fontsize=7, fontweight="bold")
            ax.set_xlabel("Time (t)", fontsize=7.5, fontweight="bold")
            ax.set_ylabel("Temp (°C)", fontsize=7.5, fontweight="bold")
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.set_xticks([])
            ax.set_yticks([-40, 0, 100])
            ax.tick_params(axis="y", labelsize=6.5)
            ax.set_xlim(-0.2, 5.9)
            ax.set_ylim(-55, 152)
            plt.tight_layout(pad=0.2)
            plt.savefig(out_png, bbox_inches="tight", dpi=180)
            plt.close("all")
            return os.path.exists(out_png)

        elif dtype in ("cooling_curve", "cooling_graph"):
            t_pts = [0, 0.9, 2.1, 3.4, 4.6, 5.5]
            temp_pts = [135, 100, 100, 0, 0, -35]
            ax.axhline(0, color="#9CA3AF", ls=":", lw=0.8)
            ax.plot(t_pts, temp_pts, color="#1E3A8A", lw=1.8, marker="o", markersize=3)
            for lbl, lx, ly in [("A", 0.05, 138), ("B", 0.85, 108), ("C", 2.05, 108), ("D", 3.35, 8), ("E", 4.55, 8), ("F", 5.38, -46)]:
                ax.text(lx, ly, lbl, fontsize=7.5, fontweight="bold", color="#DC2626")
            ax.set_xlabel("Time (t)", fontsize=7.5, fontweight="bold")
            ax.set_ylabel("Temp (°C)", fontsize=7.5, fontweight="bold")
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.set_xticks([])
            ax.set_yticks([-40, 0, 100])
            ax.tick_params(axis="y", labelsize=6.5)
            ax.set_xlim(-0.2, 5.9)
            ax.set_ylim(-55, 152)
            plt.tight_layout(pad=0.2)
            plt.savefig(out_png, bbox_inches="tight", dpi=180)
            plt.close("all")
            return os.path.exists(out_png)

        elif dtype in ("particle_states", "states_of_matter", "solid_liquid_gas"):
            # ৩টি বক্সে কঠিন (A), তরল (B), গ্যাসীয় (C) কণার বিন্যাস
            box_xs = [0.0, 1.9, 3.8]
            titles = ["(A) Solid", "(B) Liquid", "(C) Gas"]
            colors = ["#DBEAFE", "#FEF3C7", "#FCE7F3"]
            for b_i, (bx, ttl, col) in enumerate(zip(box_xs, titles, colors)):
                ax.add_patch(patches.Rectangle((bx, 0), 1.5, 1.5, facecolor=col, edgecolor="#111827", lw=1.2))
                ax.text(bx + 0.75, -0.32, ttl, ha="center", fontsize=7.5, fontweight="bold")
                if b_i == 0:
                    for gx in [0.3, 0.6, 0.9, 1.2]:
                        for gy in [0.3, 0.6, 0.9, 1.2]:
                            ax.add_patch(patches.Circle((bx + gx, gy), 0.12, facecolor="#1E3A8A", edgecolor="#111827", lw=0.5))
                elif b_i == 1:
                    pts_l = [(0.3, 0.25), (0.65, 0.3), (1.05, 0.28), (1.25, 0.55), (0.45, 0.65), (0.85, 0.68), (0.28, 0.98), (0.72, 1.02), (1.15, 0.95)]
                    for px, py in pts_l:
                        ax.add_patch(patches.Circle((bx + px, py), 0.12, facecolor="#D97706", edgecolor="#111827", lw=0.5))
                else:
                    pts_g = [(0.35, 0.35), (1.15, 0.45), (0.65, 1.15), (1.2, 1.18)]
                    for px, py in pts_g:
                        ax.add_patch(patches.Circle((bx + px, py), 0.12, facecolor="#BE185D", edgecolor="#111827", lw=0.5))
            ax.set_xlim(-0.2, 5.5)
            ax.set_ylim(-0.5, 1.75)

        elif dtype in ("bohr_atom", "atom_model", "energy_levels"):
            ax.plot(0, 0, "ro", markersize=6)
            ax.text(0, 0, "+", color="white", ha="center", va="center", fontsize=7, fontweight="bold")
            for rad, lbl in [(0.7, "n=1 (K)"), (1.25, "n=2 (L)"), (1.8, "n=3 (M)")]:
                ax.add_patch(patches.Circle((0, 0), rad, fill=False, edgecolor="#1E3A8A", lw=1.2, ls="--" if rad > 1.3 else "-"))
                ax.text(rad * 0.72, rad * 0.72, lbl, fontsize=6.8, fontweight="bold", color="#1E3A8A")
            ax.set_xlim(-2.1, 2.3)
            ax.set_ylim(-2.0, 2.0)

        elif dtype in ("activation_energy", "reaction_energy", "exothermic"):
            ax.plot([0, 0, 4.0], [3.2, 0, 0], color="#111827", lw=1.4)
            x = np.linspace(0.3, 3.6, 120)
            y = 1.6 + 1.3 * np.exp(-((x - 1.7) ** 2) / 0.35) - 0.35 * x
            ax.plot(x, y, color="#9D174D", lw=1.7)
            ax.text(-0.25, 3.1, "E", fontsize=8.5, fontweight="bold")
            ax.text(3.8, -0.25, "Reaction", ha="right", fontsize=7.5, fontweight="bold")
            ax.text(1.7, 2.75, "Ea", ha="center", fontsize=8, fontweight="bold", color="#9D174D")
            ax.set_xlim(-0.5, 4.3)
            ax.set_ylim(-0.5, 3.5)

        # === ২. পদার্থবিজ্ঞান (Physics) ===
        elif dtype in ("vt_graph", "velocity_time"):
            # বিন্দু O, A, B, C চিহ্নিত (রেখাংশ OA, AB, BC) এবং 'diagram_values' থাকলে অক্ষে মান দেখায়
            _dv = q.get("diagram_values") if isinstance(q.get("diagram_values"), dict) else {}
            ax.plot([0, 0, 4.0], [3.2, 0, 0], color="#111827", lw=1.4)
            ax.plot([0, 1.5, 3.0, 3.8], [0, 2.4, 2.4, 0], color="#1E3A8A", lw=1.7)
            ax.text(-0.25, 3.1, "v", fontsize=8.5, fontweight="bold")
            ax.text(-0.3, -0.3, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.05, -0.08, "t", fontsize=8.5, fontweight="bold")
            ax.text(1.35, 2.6, "A", fontsize=8, fontweight="bold")
            ax.text(2.95, 2.6, "B", fontsize=8, fontweight="bold")
            ax.text(3.85, 0.3, "C", fontsize=8, fontweight="bold")
            if _dv.get("v"):
                ax.plot([0, 1.5], [2.4, 2.4], color="#6B7280", lw=0.8, ls=":")
                ax.text(-0.12, 2.4, str(_dv["v"]), ha="right", va="center", fontsize=7.5)
            for _x, _k in ((1.5, "t_a"), (3.0, "t_b"), (3.8, "t_c")):
                if _dv.get(_k):
                    if _x < 3.8:
                        ax.plot([_x, _x], [0, 2.4], color="#6B7280", lw=0.8, ls=":")
                    ax.text(_x, -0.38, str(_dv[_k]), ha="center", va="top", fontsize=7.5)
            ax.set_xlim(-1.0, 4.4)
            ax.set_ylim(-0.8, 3.6)

        elif dtype in ("st_graph", "distance_time"):
            ax.plot([0, 0, 4.0], [3.2, 0, 0], color="#111827", lw=1.4)
            ax.plot([0, 1.6, 3.2], [0, 2.2, 2.2], color="#1E3A8A", lw=1.7)
            ax.text(-0.25, 3.1, "s", fontsize=8.5, fontweight="bold")
            ax.text(-0.25, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.05, -0.08, "t", fontsize=8.5, fontweight="bold")
            ax.text(0.75, 1.3, "A", fontsize=8, fontweight="bold")
            ax.text(2.35, 2.38, "B", fontsize=8, fontweight="bold")
            ax.set_xlim(-0.5, 4.4)
            ax.set_ylim(-0.5, 3.6)

        elif dtype in ("circuit_series", "circuit"):
            r1 = nums[0] if len(nums) >= 1 else "4"
            r2 = nums[1] if len(nums) >= 2 else "6"
            v_val = nums[2] if len(nums) >= 3 else "12"
            ax.plot([0, 0, 1.1], [0, 1.8, 1.8], color="#111827", lw=1.4)
            ax.plot([2.5, 3.6, 3.6, 0], [1.8, 1.8, 0, 0], color="#111827", lw=1.4)
            ax.add_patch(patches.Rectangle((1.1, 1.62), 0.55, 0.36, facecolor="#FEF3C7", edgecolor="#1E3A8A", lw=1.3))
            ax.add_patch(patches.Rectangle((1.95, 1.62), 0.55, 0.36, facecolor="#FEF3C7", edgecolor="#1E3A8A", lw=1.3))
            ax.plot([1.65, 1.95], [1.8, 1.8], color="#111827", lw=1.4)
            ax.text(1.37, 2.1, f"R1={r1}Ω", ha="center", fontsize=7.5, fontweight="bold")
            ax.text(2.22, 2.1, f"R2={r2}Ω", ha="center", fontsize=7.5, fontweight="bold")
            ax.plot([1.65, 1.65], [-0.25, 0.25], color="#DC2626", lw=2.0)
            ax.plot([1.95, 1.95], [-0.14, 0.14], color="#111827", lw=2.0)
            ax.text(1.8, -0.52, f"V = {v_val} V", ha="center", fontsize=8, fontweight="bold", color="#DC2626")
            ax.set_xlim(-0.4, 4.0)
            ax.set_ylim(-0.75, 2.5)

        elif dtype == "circuit_parallel":
            r1 = nums[0] if len(nums) >= 1 else "4"
            r2 = nums[1] if len(nums) >= 2 else "6"
            v_val = nums[2] if len(nums) >= 3 else "12"
            ax.plot([0, 0, 0.9], [0, 1.4, 1.4], color="#111827", lw=1.3)
            ax.plot([0.9, 0.9, 1.3], [0.9, 1.9, 1.9], color="#111827", lw=1.3)
            ax.plot([0.9, 1.3], [0.9, 0.9], color="#111827", lw=1.3)
            ax.add_patch(patches.Rectangle((1.3, 1.72), 0.8, 0.36, facecolor="#FEF3C7", edgecolor="#1E3A8A", lw=1.3))
            ax.add_patch(patches.Rectangle((1.3, 0.72), 0.8, 0.36, facecolor="#FEF3C7", edgecolor="#1E3A8A", lw=1.3))
            ax.plot([2.1, 2.5, 2.5], [1.9, 1.9, 0.9], color="#111827", lw=1.3)
            ax.plot([2.1, 2.5], [0.9, 0.9], color="#111827", lw=1.3)
            ax.plot([2.5, 3.4, 3.4, 0], [1.4, 1.4, 0, 0], color="#111827", lw=1.3)
            ax.text(1.7, 2.22, f"R1={r1}Ω", ha="center", fontsize=7.2, fontweight="bold")
            ax.text(1.7, 0.42, f"R2={r2}Ω", ha="center", fontsize=7.2, fontweight="bold")
            ax.plot([1.55, 1.55], [-0.22, 0.22], color="#DC2626", lw=2.0)
            ax.plot([1.85, 1.85], [-0.12, 0.12], color="#111827", lw=2.0)
            ax.text(1.7, -0.48, f"V = {v_val} V", ha="center", fontsize=7.8, fontweight="bold", color="#DC2626")
            ax.set_xlim(-0.4, 3.8)
            ax.set_ylim(-0.7, 2.6)

        elif dtype == "wave":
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

        elif dtype in ("echo_reflection", "echo", "sound_reflection"):
            # প্রতিধ্বনি ও শব্দের প্রতিফলন (৭ম অধ্যায়: তরঙ্গ ও শব্দ) — বেগ (m/s) নয়, দূরত্ব (m) নেওয়া
            body_en_digits = (stim_body_only or combined).translate(_BN_DIGITS_MAP)
            m_dist = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*(?:m|মিটার)(?!\s*/\s*s)", body_en_digits)
            d_val = m_dist.group(1) if m_dist else (nums[-1] if nums else "16.6")
            ax.add_patch(patches.Circle((0.4, 1.2), 0.28, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4))
            ax.text(0.4, 1.2, "S", ha="center", va="center", fontsize=8.5, fontweight="bold", color="#1E3A8A")
            ax.add_patch(patches.Rectangle((3.5, 0.2), 0.32, 2.0, facecolor="#CBD5E1", edgecolor="#111827", lw=1.4))
            ax.text(3.66, 2.38, "Reflector (R)", ha="center", fontsize=7.2, fontweight="bold")
            ax.annotate("", xy=(3.48, 1.48), xytext=(0.72, 1.48), arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.5))
            ax.annotate("", xy=(0.72, 0.92), xytext=(3.48, 0.92), arrowprops=dict(arrowstyle="->", color="#166534", lw=1.5, ls="--"))
            ax.text(2.1, 1.65, "Incident Sound", ha="center", fontsize=7.0, fontweight="bold", color="#DC2626")
            ax.text(2.1, 0.62, "Reflected Echo", ha="center", fontsize=7.0, fontweight="bold", color="#166534")
            ax.plot([0.4, 3.5], [0.25, 0.25], color="#374151", lw=1.0)
            ax.text(1.95, 0.02, f"d = {d_val} m", ha="center", fontsize=7.8, fontweight="bold")
            ax.set_xlim(-0.1, 4.2)
            ax.set_ylim(-0.2, 2.65)

        elif dtype in ("longitudinal_wave", "sound_compression", "compression_rarefaction"):
            # অনুদৈর্ঘ্য শব্দ তরঙ্গ: সংকোচন (C) ও প্রসারণ (R) (৭ম অধ্যায়)
            xs_bars = [0.2, 0.3, 0.4, 0.5, 0.6, 0.95, 1.35, 1.75, 2.05, 2.15, 2.25, 2.35, 2.45, 2.8, 3.2, 3.6, 3.9, 4.0, 4.1]
            for xb in xs_bars:
                ax.plot([xb, xb], [0.4, 1.8], color="#1E3A8A", lw=1.4)
            ax.text(0.4, 2.0, "C", ha="center", fontsize=8.5, fontweight="bold", color="#DC2626")
            ax.text(1.35, 2.0, "R", ha="center", fontsize=8.5, fontweight="bold", color="#166534")
            ax.text(2.25, 2.0, "C", ha="center", fontsize=8.5, fontweight="bold", color="#DC2626")
            ax.text(3.2, 2.0, "R", ha="center", fontsize=8.5, fontweight="bold", color="#166534")
            ax.annotate("", xy=(2.25, 0.15), xytext=(0.4, 0.15), arrowprops=dict(arrowstyle="<->", color="#111827", lw=1.3))
            ax.text(1.32, -0.15, "λ", ha="center", fontsize=9, fontweight="bold")
            ax.set_xlim(0.0, 4.35)
            ax.set_ylim(-0.35, 2.35)

        elif dtype in ("convex_lens", "lens"):
            ax.axhline(0, color="#111827", lw=1.2)
            ax.add_patch(patches.Ellipse((0, 0), 0.45, 2.4, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4))
            ax.plot([-2.2, 0, 2.2], [0.8, 0.8, -0.8], color="#DC2626", lw=1.2)
            ax.plot([-2.2, 2.2], [0.8, -0.8], color="#DC2626", lw=1.2)
            ax.plot([-1.1, 1.1], [0, 0], "ko", markersize=3)
            ax.text(-1.1, -0.3, "F", ha="center", fontsize=8, fontweight="bold")
            ax.text(1.1, -0.3, "F'", ha="center", fontsize=8, fontweight="bold")
            ax.text(0.1, -0.3, "O", fontsize=8, fontweight="bold")
            ax.set_xlim(-2.5, 2.5)
            ax.set_ylim(-1.5, 1.5)

        elif dtype in ("vernier_scale", "vernier", "calipers"):
            # প্রধান স্কেল ও ভার্নিয়ার স্কেল (১ম অধ্যায়: পরিমাপ)
            ax.add_patch(patches.Rectangle((0, 1.0), 4.4, 0.65, facecolor="#F3F4F6", edgecolor="#111827", lw=1.2))
            for i_m in range(0, 21):
                xm = 0.2 + i_m * 0.2
                h_t = 0.28 if i_m % 5 == 0 else 0.16
                ax.plot([xm, xm], [1.0, 1.0 + h_t], color="#111827", lw=0.9)
                if i_m % 5 == 0:
                    ax.text(xm, 1.38, str(i_m // 5), ha="center", fontsize=7, fontweight="bold")
            ax.add_patch(patches.Rectangle((1.15, 0.35), 1.9, 0.65, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.2))
            for i_v in range(0, 11):
                xv = 1.22 + i_v * 0.175
                h_v = 0.25 if i_v % 5 == 0 else 0.14
                ax.plot([xv, xv], [1.0, 1.0 - h_v], color="#1E3A8A", lw=0.9)
                if i_v % 5 == 0:
                    ax.text(xv, 0.45, str(i_v), ha="center", fontsize=6.5, fontweight="bold", color="#1E3A8A")
            ax.text(2.2, 1.8, "Main Scale (cm)", ha="center", fontsize=7.5, fontweight="bold")
            ax.text(2.1, 0.05, "Vernier Scale", ha="center", fontsize=7.5, fontweight="bold", color="#1E3A8A")
            ax.set_xlim(-0.1, 4.6)
            ax.set_ylim(-0.15, 2.05)

        elif dtype in ("inclined_plane", "force_block"):
            # আনত তল ও ব্লকের ওপর ক্রিয়াশীল বল (৩য় অধ্যায়: বল)
            ax.plot([0, 3.8, 3.8, 0], [0, 0, 2.1, 0], color="#111827", lw=1.5)
            ax.fill([0, 3.8, 3.8], [0, 0, 2.1], color="#F3F4F6")
            ang = math.atan2(2.1, 3.8)
            bx, by = 1.85, 1.85 * math.tan(ang)
            rect = patches.Rectangle((bx - 0.35, by), 0.7, 0.45, angle=math.degrees(ang), facecolor="#FEF3C7", edgecolor="#92400E", lw=1.3)
            ax.add_patch(rect)
            ax.annotate("", xy=(bx + 0.9, by + 0.5), xytext=(bx + 0.1, by + 0.25), arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.5))
            ax.text(bx + 0.95, by + 0.55, "F", fontsize=8.5, fontweight="bold", color="#DC2626")
            ax.annotate("", xy=(bx, by - 0.85), xytext=(bx, by + 0.15), arrowprops=dict(arrowstyle="->", color="#1E3A8A", lw=1.4))
            ax.text(bx + 0.1, by - 0.85, "mg", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.text(0.55, 0.12, "θ", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.2, 4.2)
            ax.set_ylim(-0.3, 2.5)

        elif dtype in ("pendulum", "simple_pendulum"):
            # সরল দোলক: বিভব শক্তি ও গতিশক্তি রূপান্তর (৪র্থ অধ্যায়: কাজ, ক্ষমতা ও শক্তি)
            ax.plot([-1.4, 1.4], [2.4, 2.4], color="#111827", lw=2.2)
            ax.plot([0, 0], [2.4, 0.5], color="#9CA3AF", ls="--", lw=1.0)
            ax.plot([0, -1.15], [2.4, 0.85], color="#1E3A8A", lw=1.4)
            ax.plot([0, 1.15], [2.4, 0.85], color="#1E3A8A", lw=1.4)
            ax.add_patch(patches.Circle((0, 0.5), 0.16, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.3))
            ax.add_patch(patches.Circle((-1.15, 0.85), 0.16, facecolor="#FBCFE8", edgecolor="#9D174D", lw=1.3))
            ax.add_patch(patches.Circle((1.15, 0.85), 0.16, facecolor="#FBCFE8", edgecolor="#9D174D", lw=1.3))
            ax.text(-1.42, 0.85, "A", fontsize=8.5, fontweight="bold", color="#9D174D")
            ax.text(0.0, 0.12, "B", ha="center", fontsize=8.5, fontweight="bold", color="#1E3A8A")
            ax.text(1.38, 0.85, "C", fontsize=8.5, fontweight="bold", color="#9D174D")
            ax.text(0.08, 2.52, "O", fontsize=8, fontweight="bold")
            ax.set_xlim(-1.8, 1.8)
            ax.set_ylim(-0.1, 2.8)

        elif dtype in ("hydraulic_press", "pascal_law", "pressure_piston"):
            # হাইড্রোলিক প্রেস / প্যাসকেলের সূত্র (৫ম অধ্যায়: পদার্থের অবস্থা ও চাপ)
            ax.fill([0.3, 0.9, 0.9, 2.3, 2.3, 3.7, 3.7, 0.3], [1.6, 1.6, 0.6, 0.6, 1.6, 1.6, 0.0, 0.0], color="#DBEAFE", edgecolor="#1E3A8A", lw=1.4)
            ax.add_patch(patches.Rectangle((0.3, 1.6), 0.6, 0.18, facecolor="#9CA3AF", edgecolor="#111827", lw=1.1))
            ax.add_patch(patches.Rectangle((2.3, 1.6), 1.4, 0.18, facecolor="#9CA3AF", edgecolor="#111827", lw=1.1))
            ax.annotate("", xy=(0.6, 1.8), xytext=(0.6, 2.5), arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.6))
            ax.annotate("", xy=(3.0, 2.55), xytext=(3.0, 1.8), arrowprops=dict(arrowstyle="->", color="#166534", lw=1.8))
            ax.text(0.6, 2.6, "F1", ha="center", fontsize=8.5, fontweight="bold", color="#DC2626")
            ax.text(3.0, 2.62, "F2", ha="center", fontsize=8.5, fontweight="bold", color="#166534")
            ax.text(0.6, 1.25, "A1", ha="center", fontsize=8, fontweight="bold")
            ax.text(3.0, 1.25, "A2", ha="center", fontsize=8, fontweight="bold")
            ax.set_xlim(0.0, 4.0)
            ax.set_ylim(-0.2, 2.95)

        elif dtype in ("archimedes_buoyancy", "buoyancy", "archimedes"):
            # আর্কিমিডিসের সূত্র ও প্লবতা (৫ম অধ্যায়: পদার্থের অবস্থা ও চাপ)
            ax.add_patch(patches.Rectangle((0.5, 0.1), 2.4, 2.1, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.5))
            ax.plot([0.5, 0.5, 2.9, 2.9], [2.5, 0.1, 0.1, 2.5], color="#111827", lw=1.6)
            ax.add_patch(patches.Rectangle((1.2, 0.8), 1.0, 0.9, facecolor="#FEF3C7", edgecolor="#92400E", lw=1.5))
            ax.text(1.7, 1.25, "Block", ha="center", va="center", fontsize=7.8, fontweight="bold", color="#92400E")
            ax.annotate("", xy=(1.7, 2.38), xytext=(1.7, 1.72), arrowprops=dict(arrowstyle="->", color="#166534", lw=1.8))
            ax.annotate("", xy=(1.7, 0.22), xytext=(1.7, 0.78), arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.8))
            ax.text(2.15, 2.25, "Fb (Up)", fontsize=7.5, fontweight="bold", color="#166534")
            ax.text(2.15, 0.35, "W (Down)", fontsize=7.5, fontweight="bold", color="#DC2626")
            ax.set_xlim(0.1, 3.5)
            ax.set_ylim(-0.1, 2.75)

        elif dtype in ("liquid_pressure_depth", "liquid_pressure", "depth_pressure"):
            # তরলের গভীরতা ও চাপ: P = hρg (৫ম অধ্যায়)
            ax.add_patch(patches.Rectangle((0.4, 0.2), 1.4, 2.3, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.5))
            ax.plot([0.4, 3.9], [0.2, 0.2], color="#111827", lw=1.5)
            t_j = np.linspace(0, 1, 50)
            ax.plot(1.8 + 0.7 * t_j, 2.0 - 1.8 * (t_j ** 2), color="#0284C7", lw=1.4)
            ax.plot(1.8 + 1.3 * t_j, 1.3 - 1.1 * (t_j ** 2), color="#0284C7", lw=1.4)
            ax.plot(1.8 + 1.9 * t_j, 0.65 - 0.45 * (t_j ** 2), color="#0284C7", lw=1.5)
            ax.text(1.62, 2.0, "A", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(1.62, 1.3, "B", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(1.62, 0.65, "C", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(0.85, 2.62, "P = hρg", ha="center", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.set_xlim(0.1, 4.1)
            ax.set_ylim(0.0, 2.9)

        elif dtype in ("barometer_torricelli", "barometer", "atmospheric_pressure"):
            # টোরিসেলির ব্যারোমিটার ও বায়ুমণ্ডলীয় চাপ (৫ম অধ্যায়)
            ax.add_patch(patches.Rectangle((0.4, 0.2), 2.8, 0.65, facecolor="#CBD5E1", edgecolor="#111827", lw=1.4))
            ax.add_patch(patches.Rectangle((1.55, 0.6), 0.5, 2.1, facecolor="#F8FAFC", edgecolor="#111827", lw=1.3))
            ax.add_patch(patches.Rectangle((1.57, 0.6), 0.46, 1.55, facecolor="#64748B", edgecolor="none"))
            ax.text(1.8, 2.42, "Vacuum", ha="center", fontsize=6.5, fontweight="bold")
            ax.annotate("", xy=(2.35, 2.15), xytext=(2.35, 0.85), arrowprops=dict(arrowstyle="<->", color="#DC2626", lw=1.3))
            ax.text(2.48, 1.5, "76 cm\nHg", va="center", fontsize=7.5, fontweight="bold", color="#DC2626")
            ax.annotate("", xy=(0.95, 0.88), xytext=(0.95, 1.45), arrowprops=dict(arrowstyle="->", color="#1E3A8A", lw=1.4))
            ax.text(0.95, 1.55, "Patm", ha="center", fontsize=7.5, fontweight="bold", color="#1E3A8A")
            ax.set_xlim(0.2, 3.6)
            ax.set_ylim(0.0, 2.95)

        elif dtype in ("temp_scale", "thermometer_scale"):
            # সেলসিয়াস, ফারেনহাইট ও কেলভিন স্কেল (৬ষ্ঠ অধ্যায়: বস্তুর ওপর তাপের প্রভাব)
            xs_s = [0.6, 1.9, 3.2]
            lbls = [("°C", "0°", "100°"), ("°F", "32°", "212°"), ("K", "273", "373")]
            for sx, (unit_s, lo_s, hi_s) in zip(xs_s, lbls):
                ax.add_patch(patches.Rectangle((sx - 0.15, 0.3), 0.3, 2.1, facecolor="#FEF3C7", edgecolor="#111827", lw=1.2))
                ax.plot([sx - 0.25, sx + 0.25], [0.6, 0.6], color="#1E3A8A", lw=1.2)
                ax.plot([sx - 0.25, sx + 0.25], [2.1, 2.1], color="#DC2626", lw=1.2)
                ax.text(sx, 2.55, unit_s, ha="center", fontsize=8.5, fontweight="bold")
                ax.text(sx + 0.32, 0.55, lo_s, fontsize=7.2, fontweight="bold", color="#1E3A8A")
                ax.text(sx + 0.32, 2.05, hi_s, fontsize=7.2, fontweight="bold", color="#DC2626")
            ax.set_xlim(0.1, 4.1)
            ax.set_ylim(0.1, 2.9)

        elif dtype in ("prism_refraction", "prism", "refraction"):
            # প্রিজমে আলোর প্রতিসরণ ও বিচ্ছুরণ (৯ম অধ্যায়: আলোর প্রতিসরণ)
            ax.plot([0.8, 3.0, 1.9, 0.8], [0.2, 0.2, 2.2, 0.2], color="#1E3A8A", lw=1.6)
            ax.fill([0.8, 3.0, 1.9], [0.2, 0.2, 2.2], color="#DBEAFE", alpha=0.55)
            ax.plot([0.0, 1.35], [0.95, 1.2], color="#DC2626", lw=1.5)
            ax.plot([1.35, 2.45], [1.2, 1.2], color="#D97706", lw=1.4)
            ax.plot([2.45, 3.7], [1.2, 0.75], color="#7C3AED", lw=1.5)
            ax.text(1.9, 2.32, "A", ha="center", fontsize=8.5, fontweight="bold")
            ax.text(0.65, 0.1, "B", fontsize=8.5, fontweight="bold")
            ax.text(3.1, 0.1, "C", fontsize=8.5, fontweight="bold")
            ax.text(0.35, 1.2, "i", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(3.25, 1.05, "e", fontsize=8, fontweight="bold", color="#7C3AED")
            ax.set_xlim(-0.2, 3.9)
            ax.set_ylim(-0.1, 2.6)

        elif dtype in ("electric_field", "charges"):
            # ধনাত্মক ও ঋণাত্মক আধানের তড়িৎ বলরেখা (১০ম অধ্যায়: স্থির বিদ্যুৎ)
            ax.add_patch(patches.Circle((-1.1, 0), 0.32, facecolor="#FEE2E2", edgecolor="#DC2626", lw=1.5))
            ax.add_patch(patches.Circle((1.1, 0), 0.32, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.5))
            ax.text(-1.1, 0, "+q1", ha="center", va="center", fontsize=7.5, fontweight="bold", color="#DC2626")
            ax.text(1.1, 0, "-q2", ha="center", va="center", fontsize=7.5, fontweight="bold", color="#1E3A8A")
            ax.annotate("", xy=(0.75, 0), xytext=(-0.75, 0), arrowprops=dict(arrowstyle="->", color="#111827", lw=1.2))
            t_arc = np.linspace(-1.0, 1.0, 60)
            ax.plot(t_arc * 0.95, 0.65 * (1 - t_arc ** 2) + 0.15, color="#374151", lw=1.0, ls="--")
            ax.plot(t_arc * 0.95, -(0.65 * (1 - t_arc ** 2) + 0.15), color="#374151", lw=1.0, ls="--")
            ax.text(0.0, -1.05, "d", ha="center", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-1.8, 1.8)
            ax.set_ylim(-1.3, 1.1)

        elif dtype in ("concave_mirror", "mirror_reflection", "spherical_mirror"):
            # অবতল দর্পণে আলোর প্রতিফলন (৮ম অধ্যায়: আলোর প্রতিফলন)
            ax.axhline(0, color="#111827", lw=1.2)
            # অবতল দর্পণের বক্ররেখা
            theta_m = np.linspace(-0.75, 0.75, 80)
            mx = 1.65 + 0.45 * np.cos(theta_m) - 0.45
            my = 1.65 * np.sin(theta_m)
            ax.plot(mx, my, color="#1E3A8A", lw=2.2)
            # পেছনের প্রলেপ (হ্যাচ লাইন)
            for ti in np.linspace(-0.65, 0.65, 9):
                hx = 1.65 + 0.45 * np.cos(ti) - 0.45
                hy = 1.65 * np.sin(ti)
                ax.plot([hx, hx + 0.14], [hy, hy + 0.08], color="#6B7280", lw=0.8)
            # প্রধান ফোকাস (F), বক্রতার কেন্দ্র (C), মেরু (P)
            ax.plot([-0.6, 0.55, 1.65], [0, 0, 0], "ko", markersize=3)
            ax.text(-0.6, -0.32, "C", ha="center", fontsize=8, fontweight="bold")
            ax.text(0.55, -0.32, "F", ha="center", fontsize=8, fontweight="bold")
            ax.text(1.78, -0.32, "P", ha="center", fontsize=8, fontweight="bold")
            # লক্ষ্যবস্তু ও আলোকরশ্মি
            ax.annotate("", xy=(-1.25, 0.85), xytext=(-1.25, 0.0), arrowprops=dict(arrowstyle="->", color="#166534", lw=1.6))
            ax.text(-1.42, 0.5, "O", fontsize=8, fontweight="bold", color="#166534")
            ax.plot([-1.25, 1.52, -0.3], [0.85, 0.85, -0.68], color="#DC2626", lw=1.2)
            ax.plot([-1.25, 0.55, 1.56], [0.85, 0.0, -0.45], color="#D97706", lw=1.1, ls="--")
            ax.set_xlim(-1.8, 2.2)
            ax.set_ylim(-1.4, 1.4)

        elif dtype in ("transformer", "electromagnet", "solenoid"):
            # ট্রান্সফরমার / তাড়িতচৌম্বক আবেশ (১২শ অধ্যায়: বিদ্যুতের চৌম্বক ক্রিয়া)
            # আয়তাকার কাঁচা লোহার কোর
            ax.add_patch(patches.Rectangle((-1.4, -1.0), 2.8, 2.0, facecolor="#E5E7EB", edgecolor="#111827", lw=1.5))
            ax.add_patch(patches.Rectangle((-0.85, -0.5), 1.7, 1.0, facecolor="#FFFFFF", edgecolor="#111827", lw=1.2))
            # মুখ্য কুণ্ডলী (বাম পাশে - Np)
            for cy in [-0.7, -0.35, 0.0, 0.35, 0.7]:
                ax.plot([-1.58, -0.78], [cy, cy + 0.12], color="#DC2626", lw=1.8)
            ax.text(-1.95, 0.0, "Vp\nNp", ha="center", va="center", fontsize=7.5, fontweight="bold", color="#DC2626")
            # গৌণ কুণ্ডলী (ডান পাশে - Ns)
            for cy in [-0.65, -0.15, 0.35]:
                ax.plot([0.78, 1.58], [cy, cy + 0.12], color="#1E3A8A", lw=1.8)
            ax.text(1.98, 0.0, "Vs\nNs", ha="center", va="center", fontsize=7.5, fontweight="bold", color="#1E3A8A")
            ax.text(0.0, -1.32, "Transformer Core", ha="center", fontsize=7.5, fontweight="bold")
            ax.set_xlim(-2.45, 2.45)
            ax.set_ylim(-1.55, 1.3)

        elif dtype in ("pn_diode", "diode", "radioactive_decay"):
            # p-n জংশন ডায়োড ও সম্মুখী বায়াস (১৩শ অধ্যায়: তেজস্ক্রিয়তা ও ইলেকট্রনিকস)
            ax.add_patch(patches.Rectangle((-1.5, -0.55), 1.5, 1.1, facecolor="#FEE2E2", edgecolor="#DC2626", lw=1.4))
            ax.add_patch(patches.Rectangle((0.0, -0.55), 1.5, 1.1, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4))
            ax.plot([0.0, 0.0], [-0.55, 0.55], color="#111827", lw=2.0, ls="--")
            ax.text(-0.75, 0.15, "p-type", ha="center", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(-0.75, -0.22, "+  +  +", ha="center", fontsize=7.5, fontweight="bold", color="#DC2626")
            ax.text(0.75, 0.15, "n-type", ha="center", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.text(0.75, -0.22, "-  -  -", ha="center", fontsize=7.5, fontweight="bold", color="#1E3A8A")
            # সার্কিট ও ব্যাটারি সংযোগ
            ax.plot([-1.5, -1.9, -1.9, -0.15], [0.0, 0.0, -1.2, -1.2], color="#111827", lw=1.2)
            ax.plot([1.5, 1.9, 1.9, 0.15], [0.0, 0.0, -1.2, -1.2], color="#111827", lw=1.2)
            ax.plot([-0.15, -0.15], [-1.42, -0.98], color="#DC2626", lw=2.0)
            ax.plot([0.15, 0.15], [-1.32, -1.08], color="#111827", lw=2.0)
            ax.text(0.0, 0.78, "p-n Junction", ha="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-2.2, 2.2)
            ax.set_ylim(-1.6, 1.05)

        # === ৩. গণিত (Math) ===
        elif dtype == "venn":
            ax.add_patch(patches.Rectangle((-2.2, -1.4), 4.4, 2.8, facecolor="#F8FAFC", edgecolor="#111827", lw=1.4))
            ax.text(1.95, 1.15, "U", fontsize=8.5, fontweight="bold")
            ax.add_patch(patches.Circle((-0.55, 0.0), 0.95, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4, alpha=0.65))
            ax.add_patch(patches.Circle((0.55, 0.0), 0.95, facecolor="#FCE7F3", edgecolor="#9D174D", lw=1.4, alpha=0.65))
            ax.text(-0.95, 0.65, "A", fontsize=8.5, fontweight="bold", color="#1E3A8A")
            ax.text(0.85, 0.65, "B", fontsize=8.5, fontweight="bold", color="#9D174D")
            ax.text(-0.85, -0.1, "1, 3", ha="center", fontsize=7.5, fontweight="bold")
            ax.text(0.0, -0.1, "2, 4", ha="center", fontsize=7.5, fontweight="bold")
            ax.text(0.85, -0.1, "5, 6", ha="center", fontsize=7.5, fontweight="bold")
            ax.set_xlim(-2.4, 2.4)
            ax.set_ylim(-1.6, 1.6)

        elif dtype in ("arrow_mapping", "mapping", "function_mapping"):
            ax.add_patch(patches.Ellipse((-1.1, 0), 1.15, 2.5, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4))
            ax.add_patch(patches.Ellipse((1.1, 0), 1.15, 2.5, facecolor="#FEF3C7", edgecolor="#92400E", lw=1.4))
            ax.text(-1.1, 1.42, "A", ha="center", fontsize=8.5, fontweight="bold", color="#1E3A8A")
            ax.text(1.1, 1.42, "B", ha="center", fontsize=8.5, fontweight="bold", color="#92400E")
            for idx_p, yp in enumerate([0.65, 0.0, -0.65], start=1):
                ax.plot(-1.1, yp, "ko", markersize=3.5)
                ax.plot(1.1, yp, "ko", markersize=3.5)
                ax.text(-1.32, yp, str(idx_p), ha="right", va="center", fontsize=7.5, fontweight="bold")
                ax.text(1.32, yp, str(idx_p * 2), ha="left", va="center", fontsize=7.5, fontweight="bold")
                ax.annotate("", xy=(0.98, yp), xytext=(-0.98, yp), arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.2))
            ax.set_xlim(-2.0, 2.0)
            ax.set_ylim(-1.6, 1.75)

        elif dtype in ("func_graph", "parabola"):
            ax.axhline(0, color="#111827", lw=1.2)
            ax.axvline(0, color="#111827", lw=1.2)
            xs = np.linspace(-1.8, 1.8, 120)
            ax.plot(xs, xs ** 2 - 0.8, color="#1E3A8A", lw=1.6)
            ax.text(1.85, -0.25, "X", fontsize=8, fontweight="bold")
            ax.text(0.12, 2.3, "Y", fontsize=8, fontweight="bold")
            ax.text(-0.22, -0.25, "O", fontsize=8, fontweight="bold")
            ax.set_xlim(-2.2, 2.2)
            ax.set_ylim(-1.2, 2.6)

        elif dtype in ("right_triangle", "triangle"):
            b_val = nums[0] if len(nums) >= 1 else "6"
            h_val = nums[1] if len(nums) >= 2 else "8"
            ax.plot([0, 4, 0, 0], [0, 0, 3, 0], color="#1E3A8A", lw=1.6)
            ax.fill([0, 4, 0], [0, 0, 3], color="#DBEAFE", alpha=0.55)
            ax.plot([0, 0.35, 0.35], [0.35, 0.35, 0], color="#1E3A8A", lw=1.0)
            ax.text(2.0, -0.45, f"Base = {b_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.text(-0.25, 1.5, f"h = {h_val} cm", ha="right", va="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-1.5, 4.6)
            ax.set_ylim(-0.8, 3.5)

        elif dtype == "equilateral_triangle":
            a_val = nums[0] if len(nums) >= 1 else "4"
            h_tri = 2 * math.sqrt(3)
            ax.plot([0, 4, 2, 0], [0, 0, h_tri, 0], color="#1E3A8A", lw=1.6)
            ax.fill([0, 4, 2], [0, 0, h_tri], color="#DBEAFE", alpha=0.55)
            ax.text(2.0, -0.45, f"a = {a_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-0.6, 4.6)
            ax.set_ylim(-0.8, h_tri + 0.5)

        elif dtype == "circle":
            r_val = nums[0] if len(nums) >= 1 else "7"
            ax.add_patch(patches.Circle((0, 0), 1.0, facecolor="#FEF3C7", edgecolor="#1E3A8A", lw=1.5))
            ax.plot([0, 1.0], [0, 0], color="#DC2626", lw=1.4)
            ax.plot(0, 0, "ko", markersize=3)
            ax.text(-0.14, -0.14, "O", fontsize=8, fontweight="bold")
            ax.text(0.5, 0.1, f"r = {r_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-1.25, 1.25)
            ax.set_ylim(-1.25, 1.25)

        elif dtype == "sector":
            ang = nums[0] if len(nums) >= 1 else "60"
            r_val = nums[1] if len(nums) >= 2 else "6"
            ang_f = float(ang) if float(ang) <= 360 else 60.0
            ax.add_patch(patches.Wedge((0, 0), 1.0, 0, ang_f, facecolor="#FBCFE8", edgecolor="#9D174D", lw=1.5))
            ax.text(0.5, -0.18, f"r = {r_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.text(0.32, 0.16, f"{ang}°", fontsize=8, fontweight="bold")
            ax.set_xlim(-0.2, 1.25)
            ax.set_ylim(-0.35, 1.15)

        elif dtype == "rectangle":
            l_val = nums[0] if len(nums) >= 1 else "12"
            w_val = nums[1] if len(nums) >= 2 else "5"
            ax.add_patch(patches.Rectangle((0, 0), 4.0, 2.2, facecolor="#FDE68A", edgecolor="#92400E", lw=1.5))
            ax.plot([0, 4.0], [0, 2.2], color="#DC2626", ls="--", lw=1.2)
            ax.text(2.0, -0.4, f"L = {l_val} cm", ha="center", fontsize=8, fontweight="bold")
            ax.text(4.15, 1.1, f"W = {w_val} cm", va="center", fontsize=8, fontweight="bold")
            ax.set_xlim(-0.4, 5.4)
            ax.set_ylim(-0.7, 2.6)

        elif dtype == "cylinder":
            r_val = nums[0] if len(nums) >= 1 else "3"
            h_val = nums[1] if len(nums) >= 2 else "7"
            ax.add_patch(patches.Ellipse((0, 0), 2.0, 0.55, facecolor="#BFDBFE", edgecolor="#1E3A8A", lw=1.4))
            ax.plot([-1.0, -1.0], [0, 2.4], color="#1E3A8A", lw=1.4)
            ax.plot([1.0, 1.0], [0, 2.4], color="#1E3A8A", lw=1.4)
            ax.add_patch(patches.Ellipse((0, 2.4), 2.0, 0.55, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4))
            ax.plot([0, 1.0], [2.4, 2.4], color="#DC2626", lw=1.2)
            ax.text(0.5, 2.52, f"r={r_val}cm", ha="center", fontsize=7.5, fontweight="bold")
            ax.text(1.15, 1.2, f"h={h_val}cm", va="center", fontsize=7.5, fontweight="bold")
            ax.set_xlim(-1.4, 2.1)
            ax.set_ylim(-0.5, 3.0)

        elif dtype == "cone":
            r_val = nums[0] if len(nums) >= 1 else "3"
            h_val = nums[1] if len(nums) >= 2 else "4"
            ax.add_patch(patches.Ellipse((0, 0), 2.0, 0.5, facecolor="#FCE7F3", edgecolor="#9D174D", lw=1.4))
            ax.plot([-1.0, 0, 1.0], [0, 2.5, 0], color="#9D174D", lw=1.5)
            ax.plot([0, 0], [0, 2.5], color="#DC2626", ls="--", lw=1.1)
            ax.plot([0, 1.0], [0, 0], color="#1E3A8A", lw=1.1)
            ax.text(0.5, -0.35, f"r={r_val}", ha="center", fontsize=7.5, fontweight="bold")
            ax.text(-0.15, 1.2, f"h={h_val}", ha="right", fontsize=7.5, fontweight="bold")
            ax.set_xlim(-1.4, 1.5)
            ax.set_ylim(-0.55, 2.8)

        elif dtype == "rhombus":
            d1_val = nums[0] if len(nums) >= 1 else "6"
            d2_val = nums[1] if len(nums) >= 2 else "8"
            ax.plot([0, 2.0, 0, -2.0, 0], [1.3, 0, -1.3, 0, 1.3], color="#1E3A8A", lw=1.6)
            ax.fill([0, 2.0, 0, -2.0], [1.3, 0, -1.3, 0], color="#E0E7FF", alpha=0.55)
            ax.plot([-2.0, 2.0], [0, 0], color="#DC2626", ls="--", lw=1.1)
            ax.plot([0, 0], [-1.3, 1.3], color="#DC2626", ls="--", lw=1.1)
            ax.text(0, -1.65, f"d1={d1_val}, d2={d2_val}", ha="center", fontsize=7.5, fontweight="bold")
            ax.set_xlim(-2.4, 2.4)
            ax.set_ylim(-1.9, 1.6)

        # === ৪. পরিসংখ্যান (Statistics) ===
        elif dtype == "histogram":
            ax.plot([0, 0, 4.2], [3.2, 0, 0], color="#111827", lw=1.4)
            bars_x = [0.4, 1.1, 1.8, 2.5, 3.2]
            bars_h = [1.0, 1.8, 2.7, 2.1, 1.2]
            for bx, bh in zip(bars_x, bars_h):
                ax.add_patch(patches.Rectangle((bx, 0), 0.7, bh, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.2))
            ax.plot([bx + 0.35 for bx in bars_x], bars_h, "ro-", lw=1.3, markersize=3)
            ax.text(-0.25, 3.1, "f", fontsize=8.5, fontweight="bold")
            ax.text(-0.25, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.25, -0.08, "X", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.5, 4.6)
            ax.set_ylim(-0.5, 3.5)

        elif dtype == "ogive":
            ax.plot([0, 0, 4.2], [3.2, 0, 0], color="#111827", lw=1.4)
            ax.plot([0.5, 1.2, 1.9, 2.6, 3.3, 3.9], [0.3, 0.8, 1.6, 2.4, 2.85, 3.0], "o-", color="#1E3A8A", lw=1.6, markersize=3.5)
            ax.text(2.1, 2.8, "Ogive", fontsize=7.8, fontweight="bold", color="#1E3A8A")
            ax.text(-0.25, 3.1, "cf", fontsize=8, fontweight="bold")
            ax.text(-0.25, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.25, -0.08, "X", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.5, 4.6)
            ax.set_ylim(-0.5, 3.5)

        # === ৫. অর্থনীতি (Economics) ===
        elif dtype in ("demand_supply", "equilibrium"):
            ax.plot([0, 0, 4.2], [3.6, 0, 0], color="#111827", lw=1.4)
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
            ax.text(-0.22, 3.55, "Y", fontsize=8.5, fontweight="bold")
            ax.text(-0.28, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.25, -0.08, "X", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.55, 4.65)
            ax.set_ylim(-0.55, 4.0)

        elif dtype == "demand_curve":
            ax.plot([0, 0, 4.2], [3.6, 0, 0], color="#111827", lw=1.4)
            ax.plot([0.6, 3.4], [3.0, 0.6], color="#1E3A8A", lw=1.7)
            ax.text(0.4, 3.05, "D", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.text(3.48, 0.48, "D'", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.text(-0.22, 3.55, "P", fontsize=8.5, fontweight="bold")
            ax.text(-0.28, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.25, -0.08, "Q", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.55, 4.65)
            ax.set_ylim(-0.55, 4.0)

        elif dtype == "supply_curve":
            ax.plot([0, 0, 4.2], [3.6, 0, 0], color="#111827", lw=1.4)
            ax.plot([0.6, 3.4], [0.6, 3.0], color="#DC2626", lw=1.7)
            ax.text(0.4, 0.45, "S", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(3.48, 3.0, "S'", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(-0.22, 3.55, "P", fontsize=8.5, fontweight="bold")
            ax.text(-0.28, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.25, -0.08, "Q", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.55, 4.65)
            ax.set_ylim(-0.55, 4.0)

        elif dtype == "ppc":
            ax.plot([0, 0, 4.2], [3.6, 0, 0], color="#111827", lw=1.4)
            t = np.linspace(0, np.pi / 2, 100)
            ax.plot(3.4 * np.cos(t), 3.0 * np.sin(t), color="#1E3A8A", lw=1.7)
            ax.text(-0.2, 3.0, "A", fontsize=8, fontweight="bold")
            ax.text(3.4, -0.32, "B", fontsize=8, fontweight="bold")
            ax.text(2.1, 2.2, "PPC", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.text(-0.22, 3.55, "Y", fontsize=8.5, fontweight="bold")
            ax.text(-0.28, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.25, -0.08, "X", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.55, 4.65)
            ax.set_ylim(-0.55, 4.0)

        elif dtype == "tu_mu":
            ax.plot([0, 0, 4.2], [3.6, 0, 0], color="#111827", lw=1.4)
            x = np.linspace(0.2, 3.6, 100)
            ax.plot(x, 2.8 * np.sin(x * np.pi / 4.2), color="#1E3A8A", lw=1.6)
            ax.plot([0.3, 3.7], [2.7, 0.2], color="#DC2626", ls="--", lw=1.4)
            ax.text(2.1, 2.9, "TU", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.text(3.55, 0.45, "MU", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(-0.22, 3.55, "Y", fontsize=8.5, fontweight="bold")
            ax.text(-0.28, -0.25, "O", fontsize=8.5, fontweight="bold")
            ax.text(4.25, -0.08, "X", fontsize=8.5, fontweight="bold")
            ax.set_xlim(-0.55, 4.65)
            ax.set_ylim(-0.55, 4.0)

        # === ৬. জীববিজ্ঞান (Biology) ===
        elif dtype == "mitochondria":
            # দ্বিস্তর ঝিল্লি, ক্রিস্টি (B), ম্যাট্রিক্স (C), অক্সিজোম (D)
            outer = patches.Ellipse((0, 0), 3.8, 1.8, facecolor="#FEF3C7", edgecolor="#92400E", lw=1.6)
            ax.add_patch(outer)
            # ভেতরের ভাঁজ (Cristae)
            cx = [-1.55, -1.2, -1.2, -0.75, -0.75, -0.25, -0.25, 0.25, 0.25, 0.75, 0.75, 1.2, 1.2, 1.55]
            cy = [0.0, 0.55, 0.15, 0.62, 0.12, 0.62, 0.12, 0.62, 0.12, 0.62, 0.15, 0.55, -0.55, 0.0]
            ax.plot(cx, cy, color="#B45309", lw=1.3)
            ax.plot([-1.55, -1.2, -1.2, -0.75, -0.75, -0.25, -0.25, 0.25, 0.25, 0.75, 0.75, 1.2],
                    [0.0, -0.55, -0.15, -0.62, -0.12, -0.62, -0.12, -0.62, -0.12, -0.62, -0.15, -0.55], color="#B45309", lw=1.3)
            ax.annotate("A", xy=(-1.35, 0.65), xytext=(-1.95, 1.05), arrowprops=dict(arrowstyle="->", lw=1.0, color="#111827"), fontsize=8, fontweight="bold")
            ax.annotate("B", xy=(-0.25, 0.35), xytext=(-0.25, 1.15), ha="center", arrowprops=dict(arrowstyle="->", lw=1.0, color="#DC2626"), fontsize=8, fontweight="bold", color="#DC2626")
            ax.annotate("C", xy=(0.5, -0.05), xytext=(1.65, -1.05), arrowprops=dict(arrowstyle="->", lw=1.0, color="#1E3A8A"), fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.plot(0.25, 0.25, "ko", markersize=2.5)
            ax.annotate("D", xy=(0.25, 0.25), xytext=(1.55, 1.05), arrowprops=dict(arrowstyle="->", lw=1.0, color="#111827"), fontsize=8, fontweight="bold")
            ax.set_xlim(-2.3, 2.3)
            ax.set_ylim(-1.35, 1.4)

        elif dtype == "chloroplast":
            # দ্বিস্তর ঝিল্লি (A), গ্রানা (B), স্ট্রোমা ল্যামেলা (C), স্ট্রোমা (D)
            ax.add_patch(patches.Ellipse((0, 0), 3.8, 1.9, facecolor="#DCFCE7", edgecolor="#166534", lw=1.6))
            ax.add_patch(patches.Ellipse((0, 0), 3.55, 1.65, fill=False, edgecolor="#15803D", lw=1.0, ls="--"))
            for gx in [-0.95, 0.0, 0.95]:
                for gy in [-0.32, -0.12, 0.08, 0.28]:
                    ax.add_patch(patches.Rectangle((gx - 0.28, gy), 0.56, 0.14, facecolor="#15803D", edgecolor="#052E16", lw=0.7))
            ax.plot([-0.67, -0.28], [0.05, 0.05], color="#166534", lw=1.4)
            ax.plot([0.28, 0.67], [0.05, 0.05], color="#166534", lw=1.4)
            ax.annotate("A", xy=(-1.55, 0.55), xytext=(-2.05, 1.05), arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.annotate("B", xy=(0.0, 0.42), xytext=(0.0, 1.15), ha="center", arrowprops=dict(arrowstyle="->", lw=1.0, color="#DC2626"), fontsize=8, fontweight="bold", color="#DC2626")
            ax.annotate("C", xy=(0.48, 0.05), xytext=(1.55, 1.05), arrowprops=dict(arrowstyle="->", lw=1.0, color="#1E3A8A"), fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.annotate("D", xy=(-0.45, -0.55), xytext=(-0.45, -1.2), ha="center", arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.set_xlim(-2.3, 2.3)
            ax.set_ylim(-1.4, 1.4)

        elif dtype == "nucleus":
            # নিউক্লীয় ঝিল্লি (A), নিউক্লিওলাস (B), ক্রোমাটিন তন্তু (C), নিউক্লিওপ্লাজম (D)
            ax.add_patch(patches.Circle((0, 0), 1.35, facecolor="#EDE9FE", edgecolor="#5B21B6", lw=1.8, ls="--"))
            ax.add_patch(patches.Circle((0, 0), 1.22, fill=False, edgecolor="#6D28D9", lw=1.0))
            ax.add_patch(patches.Circle((-0.35, 0.25), 0.36, facecolor="#7C3AED", edgecolor="#4C1D95", lw=1.2))
            t = np.linspace(0, 3 * np.pi, 120)
            ax.plot(0.45 + 0.45 * np.sin(t), -0.15 + 0.55 * np.cos(1.3 * t), color="#9D174D", lw=1.1)
            ax.annotate("A", xy=(-1.25, 0.5), xytext=(-1.95, 1.0), arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.annotate("B", xy=(-0.35, 0.6), xytext=(-0.35, 1.55), ha="center", arrowprops=dict(arrowstyle="->", lw=1.0, color="#DC2626"), fontsize=8, fontweight="bold", color="#DC2626")
            ax.annotate("C", xy=(0.65, 0.25), xytext=(1.75, 0.95), arrowprops=dict(arrowstyle="->", lw=1.0, color="#1E3A8A"), fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.annotate("D", xy=(-0.3, -0.75), xytext=(-1.65, -1.3), arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.set_xlim(-2.2, 2.2)
            ax.set_ylim(-1.6, 1.8)

        elif dtype == "plant_cell":
            # ষড়ভুজ কোষপ্রাচীর (A), বড় কোষগহ্বর (B), নিউক্লিয়াস (C), ক্লোরোপ্লাস্ট (D)
            hx = [-1.6, -0.9, 0.9, 1.6, 0.9, -0.9, -1.6]
            hy = [0.0, 1.25, 1.25, 0.0, -1.25, -1.25, 0.0]
            ax.fill(hx, hy, color="#ECFDF5", edgecolor="#065F46", lw=2.0)
            ax.add_patch(patches.Ellipse((-0.15, 0.0), 1.7, 1.15, facecolor="#DBEAFE", edgecolor="#1E40AF", lw=1.2))
            ax.add_patch(patches.Circle((0.95, 0.45), 0.28, facecolor="#DDD6FE", edgecolor="#5B21B6", lw=1.2))
            ax.add_patch(patches.Ellipse((-0.95, -0.65), 0.45, 0.22, facecolor="#16A34A", edgecolor="#14532D", lw=1.0))
            ax.annotate("A", xy=(-1.3, 0.7), xytext=(-2.05, 1.15), arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.annotate("B", xy=(-0.15, 0.1), xytext=(-0.15, 1.55), ha="center", arrowprops=dict(arrowstyle="->", lw=1.0, color="#1E40AF"), fontsize=8, fontweight="bold", color="#1E40AF")
            ax.annotate("C", xy=(1.1, 0.6), xytext=(1.9, 1.15), arrowprops=dict(arrowstyle="->", lw=1.0, color="#5B21B6"), fontsize=8, fontweight="bold", color="#5B21B6")
            ax.annotate("D", xy=(-0.95, -0.72), xytext=(-1.85, -1.35), arrowprops=dict(arrowstyle="->", lw=1.0, color="#15803D"), fontsize=8, fontweight="bold", color="#15803D")
            ax.set_xlim(-2.35, 2.35)
            ax.set_ylim(-1.6, 1.8)

        elif dtype == "animal_cell":
            # কোষঝিল্লি (A), নিউক্লিয়াস (B), সেন্ট্রিওল (C), মাইটোকন্ড্রিয়া (D)
            ax.add_patch(patches.Ellipse((0, 0), 3.2, 2.3, facecolor="#FFF7ED", edgecolor="#C2410C", lw=1.6))
            ax.add_patch(patches.Circle((0, 0), 0.55, facecolor="#EDE9FE", edgecolor="#5B21B6", lw=1.3))
            ax.add_patch(patches.Circle((0, 0), 0.18, facecolor="#5B21B6"))
            # সেন্ট্রিওল (C)
            ax.add_patch(patches.Rectangle((-0.95, 0.35), 0.22, 0.1, facecolor="#DC2626"))
            ax.add_patch(patches.Rectangle((-0.82, 0.22), 0.1, 0.22, facecolor="#DC2626"))
            # মাইটোকন্ড্রিয়া (D)
            ax.add_patch(patches.Ellipse((0.95, -0.45), 0.55, 0.25, facecolor="#FEF3C7", edgecolor="#92400E", lw=1.1))
            ax.annotate("A", xy=(-1.45, 0.5), xytext=(-2.1, 1.05), arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.annotate("B", xy=(0, 0.55), xytext=(0, 1.45), ha="center", arrowprops=dict(arrowstyle="->", lw=1.0, color="#5B21B6"), fontsize=8, fontweight="bold", color="#5B21B6")
            ax.annotate("C", xy=(-0.85, 0.45), xytext=(-1.85, -0.95), arrowprops=dict(arrowstyle="->", lw=1.0, color="#DC2626"), fontsize=8, fontweight="bold", color="#DC2626")
            ax.annotate("D", xy=(0.95, -0.55), xytext=(1.85, -1.1), arrowprops=dict(arrowstyle="->", lw=1.0, color="#92400E"), fontsize=8, fontweight="bold", color="#92400E")
            ax.set_xlim(-2.35, 2.35)
            ax.set_ylim(-1.45, 1.7)

        elif dtype == "mitosis_metaphase":
            # স্পিন্ডল যন্ত্র ও বিষুবীয় অঞ্চলে ক্রোমোজোম (Metaphase)
            ax.add_patch(patches.Circle((0, 0), 1.45, fill=False, edgecolor="#111827", lw=1.3))
            ax.plot(0, 1.25, "ro", markersize=4)
            ax.plot(0, -1.25, "ro", markersize=4)
            for x_pos in [-0.75, -0.25, 0.25, 0.75]:
                ax.plot([0, x_pos, 0], [1.25, 0, -1.25], color="#9CA3AF", lw=0.9, ls="--")
                # X আকৃতির ক্রোমোজোম
                ax.plot([x_pos - 0.12, x_pos + 0.12], [-0.18, 0.18], color="#1E3A8A", lw=2.0)
                ax.plot([x_pos - 0.12, x_pos + 0.12], [0.18, -0.18], color="#1E3A8A", lw=2.0)
                ax.plot(x_pos, 0, "ko", markersize=2.5)
            ax.text(0.18, 1.22, "A", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(1.55, 0.0, "B", va="center", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.set_xlim(-1.8, 1.9)
            ax.set_ylim(-1.65, 1.65)

        elif dtype == "mitosis_anaphase":
            # মেরুর দিকে ক্রোমাটিডের গমন (Anaphase: V/L/J আকৃতি)
            ax.add_patch(patches.Ellipse((0, 0), 2.6, 3.0, fill=False, edgecolor="#111827", lw=1.3))
            ax.plot(0, 1.28, "ro", markersize=4)
            ax.plot(0, -1.28, "ro", markersize=4)
            for x_pos in [-0.55, 0.0, 0.55]:
                ax.plot([0, x_pos], [1.28, 0.65], color="#9CA3AF", lw=0.9, ls="--")
                ax.plot([0, x_pos], [-1.28, -0.65], color="#9CA3AF", lw=0.9, ls="--")
                # উপরের দিকে V
                ax.plot([x_pos - 0.12, x_pos, x_pos + 0.12], [0.42, 0.68, 0.42], color="#1E3A8A", lw=1.9)
                # নিচের দিকে উল্টো V
                ax.plot([x_pos - 0.12, x_pos, x_pos + 0.12], [-0.42, -0.68, -0.42], color="#9D174D", lw=1.9)
            ax.text(0.18, 1.22, "P", fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(1.42, 0.55, "A", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.set_xlim(-1.7, 1.8)
            ax.set_ylim(-1.7, 1.7)

        elif dtype == "cell_cycle":
            # কোষ চক্র: G1, S, G2, M দশা পাই-ডায়াগ্রাম
            wedges = [
                (0, 140, "#DBEAFE", "G1"),
                (140, 240, "#FEF3C7", "S"),
                (240, 320, "#DCFCE7", "G2"),
                (320, 360, "#FCE7F3", "M"),
            ]
            for a1, a2, col, lbl in wedges:
                ax.add_patch(patches.Wedge((0, 0), 1.25, a1, a2, facecolor=col, edgecolor="#111827", lw=1.2))
                mid = math.radians((a1 + a2) / 2.0)
                ax.text(0.75 * math.cos(mid), 0.75 * math.sin(mid), lbl, ha="center", va="center", fontsize=8.5, fontweight="bold")
            ax.add_patch(patches.Circle((0, 0), 0.35, facecolor="white", edgecolor="#111827", lw=1.0))
            ax.set_xlim(-1.5, 1.5)
            ax.set_ylim(-1.5, 1.5)

        elif dtype == "neuron":
            # কোষদেহ (A), ডেনড্রাইট (B), অ্যাক্সন (C), মায়োলিন শিথ (D)
            ax.add_patch(patches.Circle((-1.3, 0), 0.5, facecolor="#FEF3C7", edgecolor="#92400E", lw=1.4))
            ax.add_patch(patches.Circle((-1.3, 0), 0.16, facecolor="#5B21B6"))
            for ang in [115, 145, 180, 215, 245]:
                r_a = math.radians(ang)
                ax.plot([-1.3 + 0.5 * math.cos(r_a), -1.3 + 0.95 * math.cos(r_a)],
                        [0.5 * math.sin(r_a), 0.95 * math.sin(r_a)], color="#92400E", lw=1.3)
            ax.plot([-0.8, 1.55], [0, 0], color="#1E3A8A", lw=2.0)
            for mx in [-0.45, 0.15, 0.75]:
                ax.add_patch(patches.Rectangle((mx, -0.16), 0.45, 0.32, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.1))
            for ty in [-0.35, 0.0, 0.35]:
                ax.plot([1.55, 1.95], [0, ty], color="#1E3A8A", lw=1.2)
            ax.text(-1.3, 0.72, "A", ha="center", fontsize=8, fontweight="bold")
            ax.text(-2.2, 0.55, "B", fontsize=8, fontweight="bold", color="#92400E")
            ax.text(1.75, 0.5, "C", fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.text(0.38, -0.45, "D", ha="center", fontsize=8, fontweight="bold", color="#DC2626")
            ax.set_xlim(-2.45, 2.2)
            ax.set_ylim(-1.1, 1.1)

        elif dtype == "stomata":
            # রক্ষীকোষ (A), পত্ররন্ধ্র (B), ক্লোরোপ্লাস্ট (C)
            ax.add_patch(patches.Wedge((-0.15, 0), 1.05, 90, 270, width=0.45, facecolor="#DCFCE7", edgecolor="#166534", lw=1.5))
            ax.add_patch(patches.Wedge((0.15, 0), 1.05, -90, 90, width=0.45, facecolor="#DCFCE7", edgecolor="#166534", lw=1.5))
            ax.add_patch(patches.Ellipse((0, 0), 0.42, 1.1, facecolor="#FFFFFF", edgecolor="#166534", lw=1.2))
            for cx, cy in [(-0.75, 0.35), (-0.82, -0.25), (0.75, 0.35), (0.82, -0.25)]:
                ax.add_patch(patches.Circle((cx, cy), 0.09, facecolor="#15803D"))
            ax.annotate("A", xy=(-0.95, 0.55), xytext=(-1.75, 0.95), arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.annotate("B", xy=(0.0, 0.0), xytext=(0.0, 1.35), ha="center", arrowprops=dict(arrowstyle="->", lw=1.0, color="#DC2626"), fontsize=8, fontweight="bold", color="#DC2626")
            ax.annotate("C", xy=(0.82, -0.25), xytext=(1.65, -0.85), arrowprops=dict(arrowstyle="->", lw=1.0, color="#15803D"), fontsize=8, fontweight="bold", color="#15803D")
            ax.set_xlim(-2.0, 2.0)
            ax.set_ylim(-1.35, 1.55)

        elif dtype == "five_kingdom":
            # পাঁচ রাজ্য শ্রেণিবিন্যাস (১ম অধ্যায়: জীবন পাঠ)
            ax.add_patch(patches.Rectangle((-0.65, -1.2), 1.3, 0.45, facecolor="#FEF3C7", edgecolor="#92400E", lw=1.2))
            ax.text(0.0, -0.97, "Monera", ha="center", va="center", fontsize=7.2, fontweight="bold")
            ax.add_patch(patches.Rectangle((-0.65, -0.35), 1.3, 0.45, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.2))
            ax.text(0.0, -0.12, "Protista", ha="center", va="center", fontsize=7.2, fontweight="bold")
            ax.annotate("", xy=(0, -0.35), xytext=(0, -0.75), arrowprops=dict(arrowstyle="->", lw=1.1))
            tops = [(-1.45, "Fungi", "#FCE7F3", "#9D174D"), (0.0, "Plantae", "#DCFCE7", "#166534"), (1.45, "Animalia", "#EDE9FE", "#5B21B6")]
            for tx, tlbl, fcol, ecol in tops:
                ax.add_patch(patches.Rectangle((tx - 0.6, 0.65), 1.2, 0.48, facecolor=fcol, edgecolor=ecol, lw=1.2))
                ax.text(tx, 0.89, tlbl, ha="center", va="center", fontsize=7.0, fontweight="bold", color=ecol)
                ax.annotate("", xy=(tx, 0.65), xytext=(0.0, 0.1), arrowprops=dict(arrowstyle="->", lw=1.0, color="#374151"))
            ax.set_xlim(-2.2, 2.2)
            ax.set_ylim(-1.4, 1.35)

        elif dtype == "atp_cycle":
            # ATP <-> ADP + Pi শক্তি চক্র (৪র্থ অধ্যায়: জীবনীশক্তি)
            ax.add_patch(patches.Ellipse((0, 0.9), 1.5, 0.65, facecolor="#FEF3C7", edgecolor="#B45309", lw=1.5))
            ax.text(0, 0.9, "ATP", ha="center", va="center", fontsize=9, fontweight="bold", color="#92400E")
            ax.add_patch(patches.Ellipse((0, -0.9), 1.8, 0.65, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.5))
            ax.text(0, -0.9, "ADP + Pi", ha="center", va="center", fontsize=8.2, fontweight="bold", color="#1E3A8A")
            ax.annotate("", xy=(0.75, -0.65), xytext=(0.75, 0.65), arrowprops=dict(arrowstyle="->", connectionstyle="arc3,rad=-0.45", color="#DC2626", lw=1.6))
            ax.annotate("", xy=(-0.75, 0.65), xytext=(-0.75, -0.65), arrowprops=dict(arrowstyle="->", connectionstyle="arc3,rad=-0.45", color="#166534", lw=1.6))
            ax.text(1.45, 0.0, "Energy\nOut", ha="center", va="center", fontsize=7.2, fontweight="bold", color="#DC2626")
            ax.text(-1.45, 0.0, "Energy\nIn", ha="center", va="center", fontsize=7.2, fontweight="bold", color="#166534")
            ax.set_xlim(-2.1, 2.1)
            ax.set_ylim(-1.45, 1.45)

        elif dtype == "digestive_system":
            # পাকস্থলী (A), যকৃৎ (B), অগ্ন্যাশয় (C), ক্ষুদ্রান্ত্র (D) (৫ম অধ্যায়: খাদ্য, পুষ্টি এবং পরিপাক)
            ax.plot([-0.2, -0.2], [1.6, 0.95], color="#92400E", lw=2.2)
            ax.add_patch(patches.Ellipse((0.25, 0.45), 1.25, 0.85, angle=-20, facecolor="#FEE2E2", edgecolor="#DC2626", lw=1.5))
            ax.add_patch(patches.Polygon([(-1.4, 0.8), (-0.45, 1.1), (-0.45, 0.45)], facecolor="#FDE68A", edgecolor="#92400E", lw=1.3))
            ax.add_patch(patches.Ellipse((0.15, -0.2), 1.1, 0.28, facecolor="#FEF3C7", edgecolor="#D97706", lw=1.2))
            ax.add_patch(patches.Rectangle((-0.65, -1.25), 1.3, 0.8, facecolor="#DCFCE7", edgecolor="#166534", lw=1.3))
            ax.annotate("A", xy=(0.55, 0.55), xytext=(1.55, 1.05), arrowprops=dict(arrowstyle="->", lw=1.0, color="#DC2626"), fontsize=8, fontweight="bold", color="#DC2626")
            ax.annotate("B", xy=(-0.95, 0.85), xytext=(-1.75, 1.25), arrowprops=dict(arrowstyle="->", lw=1.0, color="#92400E"), fontsize=8, fontweight="bold", color="#92400E")
            ax.annotate("C", xy=(0.55, -0.2), xytext=(1.55, -0.2), arrowprops=dict(arrowstyle="->", lw=1.0, color="#D97706"), fontsize=8, fontweight="bold", color="#D97706")
            ax.annotate("D", xy=(0.0, -1.05), xytext=(1.45, -1.25), arrowprops=dict(arrowstyle="->", lw=1.0, color="#166534"), fontsize=8, fontweight="bold", color="#166534")
            ax.set_xlim(-2.0, 2.0)
            ax.set_ylim(-1.5, 1.75)

        elif dtype == "human_heart":
            # মানব হৃৎপিণ্ডের চার প্রকোষ্ঠ: RA (A), LA (B), RV (C), LV (D) (৬ষ্ঠ অধ্যায়: জীবে পরিবহন)
            ax.add_patch(patches.Rectangle((-1.2, 0.1), 1.15, 1.0, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.4))
            ax.add_patch(patches.Rectangle((0.05, 0.1), 1.15, 1.0, facecolor="#FEE2E2", edgecolor="#DC2626", lw=1.4))
            ax.add_patch(patches.Polygon([(-1.2, 0.05), (-0.05, 0.05), (-0.05, -1.25)], facecolor="#BFDBFE", edgecolor="#1E3A8A", lw=1.4))
            ax.add_patch(patches.Polygon([(0.05, 0.05), (1.2, 0.05), (0.05, -1.25)], facecolor="#FECACA", edgecolor="#DC2626", lw=1.4))
            ax.text(-0.62, 0.6, "A (RA)", ha="center", va="center", fontsize=7.5, fontweight="bold", color="#1E3A8A")
            ax.text(0.62, 0.6, "B (LA)", ha="center", va="center", fontsize=7.5, fontweight="bold", color="#DC2626")
            ax.text(-0.48, -0.45, "C (RV)", ha="center", va="center", fontsize=7.2, fontweight="bold", color="#1E3A8A")
            ax.text(0.48, -0.45, "D (LV)", ha="center", va="center", fontsize=7.2, fontweight="bold", color="#DC2626")
            ax.set_xlim(-1.6, 1.6)
            ax.set_ylim(-1.5, 1.4)

        elif dtype == "alveolus":
            # অ্যালভিওলাস ও কৈশিক জালিকায় O2/CO2 গ্যাসীয় বিনিময় (৭ম অধ্যায়: গ্যাসীয় বিনিময়)
            ax.add_patch(patches.Circle((0, 0.3), 1.05, facecolor="#F0FDF4", edgecolor="#166534", lw=1.6))
            ax.plot([-0.25, -0.25], [1.3, 1.8], color="#166534", lw=1.5)
            ax.plot([0.25, 0.25], [1.3, 1.8], color="#166534", lw=1.5)
            ax.add_patch(patches.Rectangle((-1.8, -1.25), 3.6, 0.45, facecolor="#FEE2E2", edgecolor="#DC2626", lw=1.3))
            ax.annotate("O2", xy=(-0.35, -0.82), xytext=(-0.35, 0.15), ha="center", arrowprops=dict(arrowstyle="->", color="#1E3A8A", lw=1.5), fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.annotate("CO2", xy=(0.45, 0.15), xytext=(0.45, -0.82), ha="center", arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.5), fontsize=8, fontweight="bold", color="#DC2626")
            ax.text(0.0, 0.85, "Alveolus", ha="center", fontsize=7.5, fontweight="bold", color="#166534")
            ax.text(0.0, -1.03, "Blood Capillary", ha="center", va="center", fontsize=7.2, fontweight="bold", color="#991B1B")
            ax.set_xlim(-2.0, 2.0)
            ax.set_ylim(-1.5, 1.95)

        elif dtype == "nephron":
            # নেফ্রন: বোম্যানস ক্যাপসুল (A), গ্লোমেরুলাস (B), হেনলির লুপ (C), সংগ্রাহী নালিকা (D) (৮ম অধ্যায়: রেচন প্রক্রিয়া)
            ax.add_patch(patches.Arc((-1.0, 0.6), 1.0, 1.0, theta1=40, theta2=320, edgecolor="#1E3A8A", lw=2.0))
            ax.add_patch(patches.Circle((-1.0, 0.6), 0.28, facecolor="#FEE2E2", edgecolor="#DC2626", lw=1.3))
            ax.plot([-0.55, 0.1, 0.1, 0.55, 0.55, 1.3], [0.6, 0.6, -1.0, -1.0, 0.6, 0.6], color="#1E3A8A", lw=1.6)
            ax.plot([1.3, 1.3], [1.1, -1.2], color="#166534", lw=2.4)
            ax.annotate("A", xy=(-1.45, 0.6), xytext=(-1.95, 1.15), arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.annotate("B", xy=(-1.0, 0.85), xytext=(-1.0, 1.45), ha="center", arrowprops=dict(arrowstyle="->", lw=1.0, color="#DC2626"), fontsize=8, fontweight="bold", color="#DC2626")
            ax.annotate("C", xy=(0.32, -1.0), xytext=(0.32, -1.48), ha="center", arrowprops=dict(arrowstyle="->", lw=1.0, color="#1E3A8A"), fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.annotate("D", xy=(1.35, -0.3), xytext=(1.85, -0.3), arrowprops=dict(arrowstyle="->", lw=1.0, color="#166534"), fontsize=8, fontweight="bold", color="#166534")
            ax.set_xlim(-2.2, 2.2)
            ax.set_ylim(-1.65, 1.65)

        elif dtype == "synovial_joint":
            # সাইনোভিয়াল অস্থিসন্ধি: অস্থি (A), তরুণাস্থি (B), সাইনোভিয়াল রস (C), লিগামেন্ট (D) (৯ম অধ্যায়: দৃঢ়তা প্রদান ও চলন)
            ax.add_patch(patches.Rectangle((-0.55, 0.45), 1.1, 0.95, facecolor="#FEF3C7", edgecolor="#92400E", lw=1.5))
            ax.add_patch(patches.Rectangle((-0.55, -1.4), 1.1, 0.95, facecolor="#FEF3C7", edgecolor="#92400E", lw=1.5))
            ax.add_patch(patches.Rectangle((-0.55, 0.25), 1.1, 0.2, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.2))
            ax.add_patch(patches.Rectangle((-0.55, -0.45), 1.1, 0.2, facecolor="#DBEAFE", edgecolor="#1E3A8A", lw=1.2))
            ax.add_patch(patches.Ellipse((0, 0.0), 1.45, 0.55, facecolor="#DCFCE7", edgecolor="#166534", lw=1.2, alpha=0.6))
            ax.plot([-0.85, -0.85], [0.85, -0.85], color="#DC2626", lw=2.0)
            ax.plot([0.85, 0.85], [0.85, -0.85], color="#DC2626", lw=2.0)
            ax.annotate("A", xy=(0.55, 0.95), xytext=(1.45, 1.15), arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.annotate("B", xy=(0.55, 0.35), xytext=(1.45, 0.45), arrowprops=dict(arrowstyle="->", lw=1.0, color="#1E3A8A"), fontsize=8, fontweight="bold", color="#1E3A8A")
            ax.annotate("C", xy=(0.0, 0.0), xytext=(1.45, -0.1), arrowprops=dict(arrowstyle="->", lw=1.0, color="#166534"), fontsize=8, fontweight="bold", color="#166534")
            ax.annotate("D", xy=(-0.85, -0.3), xytext=(-1.65, -0.3), arrowprops=dict(arrowstyle="->", lw=1.0, color="#DC2626"), fontsize=8, fontweight="bold", color="#DC2626")
            ax.set_xlim(-2.0, 1.9)
            ax.set_ylim(-1.6, 1.6)

        elif dtype == "ideal_flower":
            # আদর্শ ফুল: গর্ভাশয় (A), পাপড়ি/দল (B), পরাগধানী/পুংকেশর (C), বৃতি (D) (১১শ অধ্যায়: জীবের প্রজনন)
            ax.add_patch(patches.Ellipse((-0.75, 0.45), 0.75, 1.4, angle=25, facecolor="#FCE7F3", edgecolor="#9D174D", lw=1.3))
            ax.add_patch(patches.Ellipse((0.75, 0.45), 0.75, 1.4, angle=-25, facecolor="#FCE7F3", edgecolor="#9D174D", lw=1.3))
            ax.add_patch(patches.Circle((0.0, -0.35), 0.4, facecolor="#DCFCE7", edgecolor="#166534", lw=1.4))
            ax.plot([0.0, 0.0], [0.05, 1.05], color="#166534", lw=2.0)
            ax.add_patch(patches.Ellipse((0.0, 1.1), 0.32, 0.16, facecolor="#15803D"))
            for sx in [-0.45, 0.45]:
                ax.plot([sx * 0.4, sx], [-0.15, 0.75], color="#D97706", lw=1.4)
                ax.add_patch(patches.Ellipse((sx, 0.8), 0.22, 0.14, facecolor="#F59E0B", edgecolor="#92400E", lw=1.0))
            ax.plot([-0.85, 0.0, 0.85], [-0.55, -0.85, -0.55], color="#15803D", lw=2.2)
            ax.annotate("A", xy=(0.0, -0.35), xytext=(1.45, -0.45), arrowprops=dict(arrowstyle="->", lw=1.0, color="#166534"), fontsize=8, fontweight="bold", color="#166534")
            ax.annotate("B", xy=(-0.95, 0.65), xytext=(-1.7, 1.05), arrowprops=dict(arrowstyle="->", lw=1.0, color="#9D174D"), fontsize=8, fontweight="bold", color="#9D174D")
            ax.annotate("C", xy=(0.5, 0.82), xytext=(1.45, 1.05), arrowprops=dict(arrowstyle="->", lw=1.0, color="#D97706"), fontsize=8, fontweight="bold", color="#D97706")
            ax.annotate("D", xy=(-0.65, -0.65), xytext=(-1.65, -1.0), arrowprops=dict(arrowstyle="->", lw=1.0), fontsize=8, fontweight="bold")
            ax.set_xlim(-2.0, 1.9)
            ax.set_ylim(-1.25, 1.45)

        elif dtype == "dna_helix":
            # DNA ডাবল হেলিক্স: A-T ও G-C ক্ষারক জোড় (১২শ অধ্যায়: জীবের বংশগতি ও জৈব অভিব্যক্তি)
            y_d = np.linspace(-1.4, 1.4, 140)
            x1 = 0.75 * np.sin(2.4 * y_d)
            x2 = -0.75 * np.sin(2.4 * y_d)
            ax.plot(x1, y_d, color="#1E3A8A", lw=2.0)
            ax.plot(x2, y_d, color="#DC2626", lw=2.0)
            pairs = [(-1.0, "A=T"), (-0.5, "G≡C"), (0.0, "T=A"), (0.5, "C≡G"), (1.0, "A=T")]
            for yp, plbl in pairs:
                xa = 0.75 * math.sin(2.4 * yp)
                ax.plot([-xa, xa], [yp, yp], color="#374151", lw=1.1, ls="--")
                ax.text(1.15, yp, plbl, va="center", fontsize=7.0, fontweight="bold", color="#111827")
            ax.text(0.0, 1.58, "DNA Double Helix", ha="center", fontsize=7.8, fontweight="bold")
            ax.set_xlim(-1.4, 2.0)
            ax.set_ylim(-1.6, 1.8)

        elif dtype == "energy_pyramid":
            # শক্তির পিরামিড: উৎপাদক -> ১ম -> ২য় -> ৩য় স্তর (১৩শ অধ্যায়: জীবের পরিবেশ)
            levels = [
                ((-1.6, 1.6), (-1.2, -0.6), "#DCFCE7", "#166534", "Producer (100%)"),
                ((-1.2, 1.2), (-0.6, 0.0), "#FEF3C7", "#92400E", "1st Consumer (10%)"),
                ((-0.8, 0.8), (0.0, 0.6), "#DBEAFE", "#1E3A8A", "2nd Consumer (1%)"),
                ((-0.4, 0.4), (0.6, 1.2), "#FCE7F3", "#9D174D", "Top (0.1%)"),
            ]
            for (x_l, x_r), (y_b, y_t), fcol, ecol, lbl in levels:
                ax.add_patch(patches.Polygon([(x_l, y_b), (x_r, y_b), (x_r * 0.75, y_t), (x_l * 0.75, y_t)], facecolor=fcol, edgecolor=ecol, lw=1.2))
                ax.text(0.0, (y_b + y_t) / 2.0, lbl, ha="center", va="center", fontsize=6.6, fontweight="bold", color=ecol)
            ax.set_xlim(-1.85, 1.85)
            ax.set_ylim(-1.4, 1.45)

        elif dtype == "recombinant_dna":
            # রিকম্বিনেন্ট DNA / প্লাজমিড (১৪শ অধ্যায়: জীবপ্রযুক্তি)
            ax.add_patch(patches.Circle((-1.15, 0.2), 0.65, fill=False, edgecolor="#1E3A8A", lw=2.0))
            ax.text(-1.15, -0.75, "Plasmid", ha="center", fontsize=7.2, fontweight="bold", color="#1E3A8A")
            ax.plot([-0.2, 0.35], [0.2, 0.2], color="#DC2626", lw=2.6)
            ax.text(0.07, -0.18, "Target\nGene", ha="center", fontsize=6.8, fontweight="bold", color="#DC2626")
            ax.annotate("", xy=(0.75, 0.2), xytext=(0.4, 0.2), arrowprops=dict(arrowstyle="->", lw=1.3))
            ax.add_patch(patches.Arc((1.45, 0.2), 1.15, 1.15, theta1=45, theta2=315, edgecolor="#1E3A8A", lw=2.0))
            ax.add_patch(patches.Arc((1.45, 0.2), 1.15, 1.15, theta1=-45, theta2=45, edgecolor="#DC2626", lw=2.6))
            ax.text(1.45, -0.75, "Recombinant\nDNA", ha="center", fontsize=7.0, fontweight="bold", color="#166534")
            ax.set_xlim(-2.0, 2.25)
            ax.set_ylim(-1.1, 1.15)

        else:
            plt.close("all")
            return False

        ax.set_aspect("equal")
        ax.axis("off")
        plt.tight_layout(pad=0.15)
        plt.savefig(out_png, bbox_inches="tight", dpi=180)
        plt.close("all")
        return os.path.exists(out_png)
    except Exception:
        plt.close("all")
        return False


def _has_pypdfium2() -> bool:
    try:
        import pypdfium2  # noqa: F401
        return True
    except Exception:
        return False


def _get_pdf_page_pil_image(raw_bytes: bytes, page_num: int):
    """PDF-এর নির্দিষ্ট পৃষ্ঠাকে (1-indexed) PIL Image হিসেবে রেন্ডার করে।
    ১ম অগ্রাধিকার: pypdfium2 (সম্পূর্ণ পৃষ্ঠা + লেবেল + ভেক্টর চিত্র নিখুঁতভাবে রেন্ডার করে)।
    ২য় অগ্রাধিকার: pypdf page.images (স্ক্যানড PDF-এর ব্যাকআপ)।
    """
    try:
        import pypdfium2 as pdfium
        pdf_doc_r = pdfium.PdfDocument(raw_bytes)
        if 1 <= page_num <= len(pdf_doc_r):
            bmp = pdf_doc_r[page_num - 1].render(scale=2)
            pil_out = bmp.to_pil().convert("RGB")
            try:
                pdf_doc_r.close()
            except Exception:
                pass
            return pil_out
    except Exception:
        pass

    try:
        reader = PdfReader(io.BytesIO(raw_bytes))
        if page_num < 1 or page_num > len(reader.pages):
            return None
        page = reader.pages[page_num - 1]
        best_img = None
        best_area = 0
        for img_obj in getattr(page, "images", []):
            try:
                pil_im = Image.open(io.BytesIO(img_obj.data)).convert("RGB")
                area = pil_im.width * pil_im.height
                if area > best_area:
                    best_area = area
                    best_img = pil_im
            except Exception:
                continue
        if best_img is not None and best_area >= 40000:
            return best_img
    except Exception:
        pass
    return None


def _is_non_mcq_task_box_text(txt: str) -> bool:
    """'কাজ :', 'একক কাজ', 'দলীয় কাজ' জাতীয় পাঠ্যবইয়ের অ্যাক্টিভিটি বক্স শনাক্ত করে।"""
    if not txt:
        return False
    t = unicodedata.normalize("NFC", txt).strip()
    patterns = [
        r"^\s*(?:একক\s*কাজ|দলীয়\s*কাজ|দলীয়\s*কাজ|জোড়ায়\s*কাজ|জোড়ায়\s*কাজ|বাড়ির\s*কাজ|বাড়ির\s*কাজ|কাজ\s*[:：])",
        r"ধারাবাহিকভাবে\s*লিখো",
        r"নিজে\s*করো",
        r"উত্তর\s*লিখ",
    ]
    return any(re.search(p, t) for p in patterns)


def _extract_book_figure_crop(page_num: int, figure_desc: str, out_png: str) -> bool:
    """আপলোড করা PDF বইয়ের নির্দিষ্ট পৃষ্ঠা থেকে Gemini Vision-এর সাহায্যে
    আসল একটি একক চিত্র/গ্রাফ (Single Diagram/Graph) শনাক্ত করে হুবহু ক্রপ করে PNG তৈরি করে।
    কোনো মাল্টি-প্যানেল কোলাজ বা 'কাজ :' টেক্সট-বক্স কখনোই ক্রপ করবে না।
    """
    try:
        p_no = int(str(page_num).translate(_BN_DIGITS_MAP))
    except Exception:
        return False

    pdf_doc = _find_pdf_doc()
    if not pdf_doc or not pdf_doc.get("raw_bytes") or "client" not in st.session_state:
        return False

    page_img = _get_pdf_page_pil_image(pdf_doc["raw_bytes"], p_no)
    if page_img is None:
        return False

    try:
        img_buf = io.BytesIO()
        page_img.save(img_buf, format="JPEG", quality=88)
        img_bytes = img_buf.getvalue()

        desc_clean = (figure_desc or "প্রধান বৈজ্ঞানিক চিত্র বা গ্রাফ").strip()
        box_prompt = (
            f"এই পাঠ্যবইয়ের পৃষ্ঠাটি থেকে '{desc_clean}' চিত্রটি (একটি একক গ্রাফ, রেখাচিত্র বা বৈজ্ঞানিক ডায়াগ্রাম) খুঁজে বের করো। "
            "কঠোর নিয়ম: "
            "১) কেবল একটি একক (Single) গ্রাফ বা ডায়াগ্রামের বাউন্ডিং বক্স দাও; একাধিক আলাদা ছবি বা গ্রাফ জোড়া দিয়ে কোলাজ (collage) বানাবে না। "
            "২) 'কাজ :', 'একক কাজ', 'দলীয় কাজ' বা কোনো কেবল-লেখা (text-only) বক্সকে চিত্র হিসেবে ধরবে না। "
            "৩) অক্ষের লেবেল (X, Y, O, বিন্দু ও রেখা) যেন কাটা না পড়ে সেভাবে নির্ভুল বাউন্ডিং বক্স "
            "0 থেকে 1000 স্কেলে শুধুমাত্র এই JSON ফরম্যাটে দাও: "
            '{"box_2d": [ymin, xmin, ymax, xmax], "is_single_diagram": true, "caption": "চিত্রের শিরোনাম"} '
            'আর এই পৃষ্ঠায় কোনো প্রকৃত চিত্র/গ্রাফ না থাকলে {"box_2d": null, "is_single_diagram": false} দাও।'
        )
        part = types.Part.from_bytes(data=img_bytes, mime_type="image/jpeg")
        res = _generate_content_with_fallback(
            st.session_state.client,
            contents=[part, box_prompt],
            config=types.GenerateContentConfig(temperature=0.05),
        )
        jm = re.search(r"\{.*\}", res.text or "", re.DOTALL)
        if not jm:
            return False
        parsed = json.loads(jm.group(0))
        if parsed.get("is_single_diagram") is False:
            return False
        cap_txt = str(parsed.get("caption") or "")
        if _is_non_mcq_task_box_text(cap_txt):
            return False
        box = parsed.get("box_2d")
        if not isinstance(box, list) or len(box) != 4:
            return False
        ymin, xmin, ymax, xmax = [float(v) for v in box]
        if ymax <= ymin or xmax <= xmin:
            return False

        # পৃষ্ঠার ৭৫% এর বেশি জুড়ে থাকলে সেটি কোলাজ বা পুরো পৃষ্ঠা — বাতিল
        box_w_norm = xmax - xmin
        box_h_norm = ymax - ymin
        if box_w_norm > 880 and box_h_norm > 620:
            return False

        w, h = page_img.size
        pad_x = int(w * 0.015)
        pad_y = int(h * 0.015)
        left = max(0, int((xmin / 1000.0) * w) - pad_x)
        top = max(0, int((ymin / 1000.0) * h) - pad_y)
        right = min(w, int((xmax / 1000.0) * w) + pad_x)
        bottom = min(h, int((ymax / 1000.0) * h) + pad_y)

        cw = right - left
        ch = bottom - top
        if cw < 85 or ch < 85:
            return False
        aspect = cw / float(max(1, ch))
        # অতি-চওড়া টেক্সট-বক্স বা ব্যানার বাতিল
        if aspect > 2.35 or aspect < 0.42:
            return False

        cropped = page_img.crop((left, top, right, bottom))
        cropped.save(out_png, format="PNG")
        return os.path.exists(out_png)
    except Exception:
        return False


def _extract_embedded_figures_from_page(raw_bytes: bytes, page_num: int) -> list:
    """টেক্সট/ডিজিটাল PDF-এর একটি পৃষ্ঠা থেকে সরাসরি এমবেডেড ছবি (চিত্র/ডায়াগ্রাম) বের করে।
    খুব ছোট আইকন (<90px) বা পুরো স্ক্যানড পৃষ্ঠা বাদ দেয়।
    """
    results = []
    try:
        reader = PdfReader(io.BytesIO(raw_bytes))
        if page_num < 1 or page_num > len(reader.pages):
            return results
        page = reader.pages[page_num - 1]
        raw_imgs = list(getattr(page, "images", []))
        if not raw_imgs:
            return results
        pil_items = []
        for im_obj in raw_imgs:
            try:
                pil_im = Image.open(io.BytesIO(im_obj.data)).convert("RGB")
                w, h = pil_im.size
                if w >= 90 and h >= 75:
                    aspect = w / max(1.0, float(h))
                    if 0.25 <= aspect <= 4.5:
                        sig = hashlib.md5(im_obj.data[:2048]).hexdigest()[:12]
                        pil_items.append((pil_im, w * h, sig))
            except Exception:
                continue
        # যদি পৃষ্ঠায় মাত্র ১টি বিশাল স্ক্যানড ছবি থাকে (যেমন >900x1200 পুরো পৃষ্ঠা), তবে সেটি আলাদা চিত্র নয়—পুরো পৃষ্ঠা
        if len(pil_items) == 1:
            im0, area0, _ = pil_items[0]
            if im0.height > im0.width * 1.15 and area0 >= 600000:
                return []
        for pil_im, _, sig in pil_items:
            results.append((pil_im, sig))
    except Exception:
        pass
    return results


def _auto_attach_book_figures(
    questions_batch: list[dict],
    existing_questions: list[dict],
    subject_name: str,
    max_target: int = 3,
) -> int:
    """স্বয়ংক্রিয় বুক-ইমেজ এক্সট্র্যাক্টর: পঠিত PDF অধ্যায়ের পৃষ্ঠাগুলো থেকে বইয়ের আসল চিত্র
    (সরাসরি এমবেডেড ইমেজ অথবা স্ক্যানড পৃষ্ঠা থেকে Vision ক্রপ) বের করে প্রাসঙ্গিক প্রশ্নে যুক্ত করে।
    """
    subj = unicodedata.normalize("NFC", subject_name or "").lower()
    if any(k in subj for k in ("বাংলা", "ইতিহাস", "পৌরনীতি", "সমাজ", "ইসলাম", "english", "ইংরেজি")):
        return 0

    pdf_doc = _find_pdf_doc()
    if not pdf_doc or not pdf_doc.get("raw_bytes"):
        return 0

    all_so_far = list(existing_questions or []) + list(questions_batch or [])
    cur_fig_cnt = sum(
        1 for q in all_so_far
        if q.get("book_figure") or q.get("book_figure_path") or q.get("stimulus_diagram_code")
    )
    if cur_fig_cnt >= max_target:
        return 0

    needed = max_target - cur_fig_cnt
    page_range = st.session_state.get("last_read_pages_range")
    total_p = pdf_doc.get("total_pages", 1)
    if isinstance(page_range, (tuple, list)) and len(page_range) == 2:
        s_p, e_p = max(1, int(page_range[0])), min(total_p, int(page_range[1]))
    else:
        s_p, e_p = 1, min(total_p, 15)

    raw_bytes = pdf_doc["raw_bytes"]
    extracted_paths: list[tuple[int, str]] = []
    seen_sigs: set[str] = set()

    # ধাপ ১: pypdfium2 থাকলে পূর্ণ পৃষ্ঠা রেন্ডার করে Gemini Vision দিয়ে লেবেলসহ আসল চিত্র ক্রপ করা
    if _has_pypdfium2() and "client" in st.session_state:
        doc_key = pdf_doc.get("name", "book.pdf")
        no_fig_cache = st.session_state.setdefault("_book_no_fig_pages", set())
        pages_list_ref = pdf_doc.get("pages") or []
        ocr_chunk_map = pdf_doc.get("ocr_chunk_cache") or {}

        fig_hint_pages = []
        fallback_cand_pages = []
        for p_no in range(s_p, e_p + 1):
            if (doc_key, p_no) in no_fig_cache:
                continue
            p_txt_check = ""
            if 0 <= (p_no - 1) < len(pages_list_ref) and pages_list_ref[p_no - 1]:
                p_txt_check = pages_list_ref[p_no - 1]
            elif p_no in ocr_chunk_map:
                p_txt_check = ocr_chunk_map[p_no]
            if p_txt_check and re.search(r"(?:চিত্র|figure|fig\.)", p_txt_check, re.IGNORECASE):
                fig_hint_pages.append(p_no)
            else:
                fallback_cand_pages.append(p_no)

        if fig_hint_pages:
            sample_pages = fig_hint_pages[: min(needed + 2, 5)]
        elif fallback_cand_pages:
            step_f = max(1, len(fallback_cand_pages) // 4)
            sample_pages = fallback_cand_pages[::step_f][:4]
        else:
            sample_pages = []

        for p_no in sample_pages:
            if len(extracted_paths) >= needed:
                break
            out_p = f"_book_crop_fig_{int(time.time() * 1000)}_{p_no}.png"
            ok = _extract_book_figure_crop(p_no, "পাঠ্যবইয়ের মূল বৈজ্ঞানিক চিত্র বা ডায়াগ্রাম", out_p)
            if ok and os.path.exists(out_p):
                extracted_paths.append((p_no, out_p))
            else:
                no_fig_cache.add((doc_key, p_no))

    # ধাপ ২: ব্যাকআপ হিসেবে সরাসরি এমবেডেড ছবি (ডিজিটাল PDF) খোঁজা
    if len(extracted_paths) < needed:
        for p_no in range(s_p, min(e_p + 1, s_p + 25)):
            if len(extracted_paths) >= needed:
                break
            emb_list = _extract_embedded_figures_from_page(raw_bytes, p_no)
            for idx_e, (pil_im, sig) in enumerate(emb_list):
                if sig in seen_sigs:
                    continue
                seen_sigs.add(sig)
                out_p = f"_book_auto_fig_{int(time.time() * 1000)}_{p_no}_{idx_e}.png"
                try:
                    pil_im.save(out_p, format="PNG")
                    if os.path.exists(out_p):
                        extracted_paths.append((p_no, out_p))
                except Exception:
                    pass
                if len(extracted_paths) >= needed:
                    break

    if not extracted_paths:
        return 0

    # একই ছবির ডুপ্লিকেট SHA-256 হ্যাশ দিয়ে আটকে দেওয়া
    used_img_hashes = set()
    for prev_q in (existing_questions or []):
        prev_p = prev_q.get("book_figure_path")
        if prev_p and os.path.exists(prev_p):
            try:
                with open(prev_p, "rb") as pf:
                    used_img_hashes.add(hashlib.sha256(pf.read()).hexdigest())
            except Exception:
                pass

    unique_extracted = []
    for p_no, fig_path in extracted_paths:
        if not os.path.exists(fig_path):
            continue
        try:
            with open(fig_path, "rb") as ff:
                f_hash = hashlib.sha256(ff.read()).hexdigest()
            if f_hash in used_img_hashes:
                os.remove(fig_path)
                continue
            used_img_hashes.add(f_hash)
            unique_extracted.append((p_no, fig_path))
        except Exception:
            continue

    if not unique_extracted:
        return 0

    # কেবল যেসব প্রশ্নে সত্যিই চিত্র/লেখচিত্র/রেখাচিত্র/গঠনের কথা আছে, শুধু সেগুলোতেই বইয়ের চিত্র বসানো
    # (অপ্রাসঙ্গিক সাধারণ প্রশ্নে জোর করে ছবি ঢোকানো বন্ধ)
    fig_trigger_kws = ("চিত্র", "লেখচিত্র", "রেখাচিত্র", "গ্রাফ", "গঠন", "ডায়াগ্রাম", "ডায়াগ্রাম", "বক্ররেখা")
    candidates = [
        q for q in questions_batch
        if not q.get("book_figure") and not q.get("book_figure_path")
        and not q.get("stimulus_diagram_code") and not q.get("diagram_type")
        and not q.get("stimulus_table")
        and any(
            k in f"{q.get('stimulus_title', '')} {q.get('stimulus_text', '')} {q.get('question_text', '')}"
            for k in fig_trigger_kws
        )
    ]

    attached = 0
    for (p_no, fig_path), q in zip(unique_extracted, candidates):
        q["book_figure_path"] = fig_path
        q["book_figure_page"] = p_no
        if not (q.get("stimulus_title") or "").strip():
            q["stimulus_title"] = "নিচের চিত্রটি লক্ষ্য কর:"
        attached += 1

    # অব্যবহৃত ক্রপ ফাইলগুলো মুছে ফেলা
    used_now = {q.get("book_figure_path") for q in candidates if q.get("book_figure_path")}
    for _, fp in unique_extracted:
        if fp not in used_now and os.path.exists(fp):
            try:
                os.remove(fp)
            except Exception:
                pass

    return attached


_PLOT_ALLOWED_IMPORTS = {
    "numpy", "math", "matplotlib", "matplotlib.pyplot", "matplotlib.patches",
    "matplotlib.path", "matplotlib.lines", "matplotlib.colors",
}
_PLOT_BLOCKED_NAMES = {
    "open", "eval", "exec", "compile", "getattr", "setattr", "delattr", "globals",
    "locals", "vars", "input", "breakpoint", "exit", "quit", "help", "memoryview",
    "type", "object", "super", "classmethod", "staticmethod", "property",
}


def _plot_restricted_import(name, globals=None, locals=None, fromlist=(), level=0):
    if level != 0 or name not in _PLOT_ALLOWED_IMPORTS:
        raise ImportError(f"'{name}' মডিউল এই কোডে অনুমোদিত নয়")
    return __import__(name, globals, locals, fromlist, level)


_PLOT_SAFE_BUILTINS = {
    n: __builtins__[n] if isinstance(__builtins__, dict) else getattr(__builtins__, n)
    for n in (
        "abs", "all", "any", "bool", "dict", "enumerate", "float", "int", "len", "list",
        "max", "min", "range", "round", "set", "sorted", "str", "sum", "tuple", "zip",
        "map", "filter", "pow", "reversed", "isinstance", "print", "divmod", "complex",
        "True", "False", "None", "Exception", "ValueError", "slice",
    )
}
_PLOT_SAFE_BUILTINS["__import__"] = _plot_restricted_import


def _check_plot_code(code: str):
    """মডেলের লেখা matplotlib কোডে বিপজ্জনক অংশ (ফাইল/ইমপোর্ট/ডান্ডার অ্যাক্সেস) থাকলে আটকায়।"""
    import ast as _ast
    tree = _ast.parse(code)
    for node in _ast.walk(tree):
        if isinstance(node, _ast.Import):
            for a in node.names:
                if a.name not in _PLOT_ALLOWED_IMPORTS:
                    raise ValueError(f"অনুমোদিত নয়: import {a.name}")
        elif isinstance(node, _ast.ImportFrom):
            if node.level != 0 or (node.module or "") not in _PLOT_ALLOWED_IMPORTS:
                raise ValueError(f"অনুমোদিত নয়: from {node.module} import ...")
        elif isinstance(node, _ast.Attribute) and node.attr.startswith("_"):
            raise ValueError("অনুমোদিত নয়: লুকানো (_) অ্যাট্রিবিউট")
        elif isinstance(node, _ast.Name) and (node.id.startswith("__") or node.id in _PLOT_BLOCKED_NAMES):
            raise ValueError(f"অনুমোদিত নয়: {node.id}")


def _run_plot_code(code: str, extra: dict):
    """সীমাবদ্ধ পরিবেশে matplotlib কোড চালায় (fig, ax, plt, np, math, patches সরবরাহ করা হয়)।"""
    _check_plot_code(code)
    try:
        import numpy as _np
        import matplotlib.patches as _patches
    except Exception:
        _np, _patches = None, None
    env = {"plt": plt, "math": math, "np": _np, "patches": _patches}
    env.update(extra)
    env["__builtins__"] = _PLOT_SAFE_BUILTINS
    exec(compile(code, "<plot>", "exec"), env)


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
    clean_code = _sanitize_matplotlib_code(matplotlib_code)
    try:
        _run_plot_code(clean_code, {"fig": fig, "ax": ax})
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


def _resolve_correct_label(raw_corr, options) -> str:
    """উত্তর থেকে ক/খ/গ/ঘ বের করে। বোঝা না গেলে ফাঁকা রাখে, অনুমান করে "ক" বসায় না।"""
    labels = {"ক": "ক", "খ": "খ", "গ": "গ", "ঘ": "ঘ", "a": "ক", "b": "খ", "c": "গ", "d": "ঘ"}
    txt = str(raw_corr).strip()
    bare = txt.strip("()[].। ").lower()
    if bare in labels:
        return labels[bare]
    norm = lambda v: re.sub(r"\s+", "", str(v)).lower()
    hits = [i for i, o in enumerate(options[:4]) if txt and norm(o) == norm(txt)]
    if len(hits) == 1:
        return "কখগঘ"[hits[0]]
    if bare in ("1", "2", "3", "4"):
        return "কখগঘ"[int(bare) - 1]
    m = re.match(r"^(?:(?:option|অপশন|উত্তর)\s*[:：\-]?\s*)?\(?([a-dকখগঘ])(?:[\)\.।:]|$)", txt, re.IGNORECASE)
    return labels[m.group(1).lower()] if m else ""


def _split_roman_statements(text: str):
    """লেখার ভেতরের i, ii, iii বিবৃতি আলাদা করে (i. / i) / (i) / i। সব ধরন)।"""
    marks, want, pos = [], ["i", "ii", "iii"], 0
    for label in want:
        m = re.compile(r"(?<![A-Za-z])\(?" + label + r"\s*[\.\)।]\s*").search(text or "", pos)
        if not m:
            return None
        marks.append(m)
        pos = m.end()
    last = text[marks[2].end():]
    prompt = ""
    at = last.find("নিচের কোনটি")
    if at >= 0:
        last, prompt = last[:at], last[at:].strip()
    bodies = [text[marks[0].end():marks[1].start()], text[marks[1].end():marks[2].start()], last]
    if not all(b.strip() for b in bodies):
        return None
    romans = [f"{lbl}. {b.strip()}" for lbl, b in zip(want, bodies)]
    return text[:marks[0].start()].strip(), romans, prompt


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
    q_text = q_text.replace("\\n", "\n")
    q_text = _fix_bangla_glitches(re.sub(r"^[০-৯0-9]+[\.\)]\s*", "", q_text).strip())

    stim_title = _fix_bangla_glitches(str(q.get("stimulus_title") or q.get("context_title") or "").strip())
    stim_text = _fix_bangla_glitches(str(q.get("stimulus_text") or q.get("stimulus") or q.get("passage") or q.get("context") or "").strip())

    # প্রশ্নের ভেতরে ঢুকে পড়া "(চিত্র: ...)" বা "(Figure: ...)" বর্ণনা সরানো
    q_text = re.sub(r"\(\s*(?:চিত্র|Figure|Fig\.?)\s*[:：][^\)]+\)\s*", "", q_text, flags=re.IGNORECASE).strip()
    stim_text = re.sub(r"\(\s*(?:চিত্র|Figure|Fig\.?)\s*[:：][^\)]+\)\s*", "", stim_text, flags=re.IGNORECASE).strip()

    # মূল প্রশ্নের শুরুতে "উদ্দীপক ৩: চিত্রটি লক্ষ্য করে ১৩ ও ১৪ নং প্রশ্নের উত্তর দাও:" ঢুকে থাকলে আলাদা করা
    m_hdr_in_q = re.match(
        r"^(?:উদ্দীপক\s*[০-৯0-9]*\s*[:：\-–]?\s*)?((?:নিচের\s+)?(?:চিত্রটি|উদ্দীপকটি)\s*(?:লক্ষ্য\s*করে|লক্ষ\s*করে|পড়ে|পড়ে)\s*[০-৯0-9\sওথেকে\-–]+নং\s*প্রশ্নের\s*উত্তর\s*দাও\s*[:：]?)\s*(.+)$",
        q_text,
        re.DOTALL,
    )
    if m_hdr_in_q:
        if not stim_title:
            stim_title = m_hdr_in_q.group(1).strip()
        q_text = m_hdr_in_q.group(2).strip()

    # মূল প্রশ্নের শুরুতেই "উদ্দীপক ১: <ঘটনা> <মূল প্রশ্ন>" একসাথে ঢুকে থাকলে আলাদা ব্লকে নেওয়া
    m_inline_stim = re.match(r"^(উদ্দীপক(?:\s*[০-৯0-9]+)?)\s*(?:[:：]|[\-–](?!এর))\s*(.+)$", q_text, re.DOTALL)
    if m_inline_stim and not stim_text:
        full_body = m_inline_stim.group(2).strip()
        split_pats = [
            r"(?=(?:উদ্দীপকের|উক্ত)\s+(?:ঘটনাটি|অর্থনীতিটি|সমস্যাটি|আলোকে|তথ্য))",
            r"(?=(?:জনাব\s+[\u0980-\u09FF]+\s+সমস্যাটি|কলমটির\s+|বস্তুটির\s+|লেন্সটির\s+|দর্পণটির\s+))",
            r"(?=এটি\s+(?:কোন|অর্থনীতির\s+কোন))",
            r"(?<=[।\.\?!])\s+(?=[^।\.\?!]+\?\s*$)",
        ]
        did_split = False
        for sp_pat in split_pats:
            parts_sp = re.split(sp_pat, full_body, maxsplit=1)
            if len(parts_sp) == 2 and len(parts_sp[0].strip()) >= 15 and len(parts_sp[1].strip()) >= 12:
                if not stim_title:
                    stim_title = f"{m_inline_stim.group(1).strip()}:"
                stim_text = parts_sp[0].strip()
                q_text = parts_sp[1].strip()
                did_split = True
                break
        if not did_split:
            q_text = full_body

    # "উদ্দীপক ৫-এর আলোকে," বা "উদ্দীপক ৬-এর আলোকে," জাতীয় নম্বর বিভ্রাট পরিষ্কার করা
    q_text = re.sub(r"^উদ্দীপক\s*[০-৯0-9]+\s*-?এর\s+আলোকে\s*[,،:]?\s*", "উদ্দীপকের আলোকে, ", q_text)
    stim_table = q.get("stimulus_table") or q.get("table")
    stim_diag_code = str(q.get("stimulus_diagram_code") or q.get("diagram_code") or q.get("figure_code") or q.get("plot_code") or q.get("matplotlib_code") or "").strip()
    diagram_type = str(q.get("diagram_type") or q.get("figure_type") or q.get("preset_diagram") or "").strip().lower()

    romans = q.get("roman_statements") or q.get("statements") or []
    if isinstance(romans, str):
        romans = [_fix_bangla_glitches(ln.strip()) for ln in romans.replace("\\n", "\n").splitlines() if ln.strip()]
    elif isinstance(romans, list):
        romans = [_fix_bangla_glitches(str(ln).replace("\\n", " ").strip()) for ln in romans if str(ln).strip()]
    roman_prompt = _fix_bangla_glitches(str(q.get("roman_prompt") or "").strip())

    if len(romans) < 3:
        for src in ("question", "stimulus"):
            found_r = _split_roman_statements(q_text if src == "question" else stim_text)
            if found_r:
                if src == "question":
                    q_text = found_r[0]
                else:
                    stim_text = found_r[0]
                romans = found_r[1]
                roman_prompt = roman_prompt or found_r[2]
                break

    # যদি question_text-এর ভেতরেই i., ii., iii. ঢুকে থাকে, তবে তা আলাদা করে ডাবল প্রিন্ট বন্ধ করা
    if romans:
        q_text = re.split(r"(?:\n|\s+)(?:i\.|\(i\))\s+", q_text, maxsplit=1)[0].strip()
    elif re.search(r"(?:\n|\s)i\.\s+.+(?:\n|\s)ii\.\s+", q_text, re.DOTALL):
        parts_r = re.split(r"\n+", q_text)
        extracted_romans = [p.strip() for p in parts_r if re.match(r"^(?:i|ii|iii)[\.\)]\s*", p.strip())]
        non_romans = [p.strip() for p in parts_r if p.strip() and not re.match(r"^(?:i|ii|iii)[\.\)]\s*", p.strip())]
        if extracted_romans:
            romans = extracted_romans
            q_text = " ".join(non_romans).strip()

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

    raw_corr = q.get("correct_option") or q.get("answer") or q.get("correct") or ""
    if isinstance(raw_corr, dict):
        raw_corr = raw_corr.get("code") or raw_corr.get("answer") or raw_corr.get("text") or ""
    corr_bn = _resolve_correct_label(raw_corr, opt_vals)

    expl = _fix_bangla_glitches(str(q.get("explanation") or q.get("explain") or "").strip())

    # বহুপদী প্রশ্নের ভুল বা পুনরাবৃত্ত শিরোনাম স্বয়ংক্রিয়ভাবে সংশোধন
    if "বহুপদী সমাপ্তিসূচক প্রশ্ন" in q_text:
        q_text = "নিচের তথ্যগুলো লক্ষ কর:"
    elif romans and (not q_text.strip() or re.fullmatch(r"(?:নিচের\s+কোনটি\s+সঠিক\??|কোনটি\s+সঠিক\??)", q_text.strip())):
        q_text = "নিচের তথ্যগুলো লক্ষ কর:"

    # ৩টি বহুপদী বিবৃতি (i, ii, iii) থাকলে অপশন (ঘ)-এ অতিরিক্ত ৪র্থ শব্দ (যেমন 'i, ii, iii ও সংগঠন') পরিষ্কার করা
    if isinstance(romans, list) and len(romans) == 3:
        for oi in range(len(opt_vals)):
            ov = str(opt_vals[oi]).strip()
            if re.match(r"^i\s*,\s*ii\s*(?:,|ও)\s*iii\s*(?:ও|,)\s*[\u0980-\u09FFa-zA-Z]+", ov):
                opt_vals[oi] = "i, ii ও iii"

    # প্রশ্নের ভেতরে 'উদ্দীপক: ... প্রশ্ন: ...' ফরম্যাটে উদ্দীপক ঢুকে থাকলে আলাদা করা
    m_qp_split = re.match(
        r"^উদ্দীপক\s*[:：]\s*(.+?)\s*প্রশ্ন\s*[:：]\s*(.+)$",
        q_text,
        re.DOTALL,
    )
    if m_qp_split:
        extracted_st = m_qp_split.group(1).strip()
        if not stim_text:
            stim_text = extracted_st
        q_text = m_qp_split.group(2).strip()
    else:
        q_text = re.sub(r"^প্রশ্ন\s*[:：]\s*", "", q_text).strip()

    # উদ্দীপকের বাক্যটি প্রশ্নের (question_text) শুরুতে হুবহু পুনরাবৃত্তি হলে স্বয়ংক্রিয়ভাবে ছেঁটে ফেলা
    if stim_text and q_text:
        st_clean_cmp = stim_text.strip()
        if q_text.startswith(st_clean_cmp):
            q_text = q_text[len(st_clean_cmp):].lstrip(" ।:;-\n").strip()
        else:
            first_st_sent = st_clean_cmp.split("।")[0].strip()
            if len(first_st_sent) >= 14 and q_text.startswith(first_st_sent):
                q_text = q_text[len(first_st_sent):].lstrip(" ।:;-\n").strip()

    # চিত্রভিত্তিক উদ্দীপকে 'নিচের চিত্রে ... দেখা যাচ্ছে/দেখানো হয়েছে।' বাক্যটি প্রশ্নের শুরুতে থাকলে বাদ দেওয়া
    if (diagram_type or stim_diag_code or q.get("book_figure") or q.get("book_figure_path")) and q_text:
        q_text = re.sub(
            r"^নিচের\s+(?:চিত্রে|উৎপাদন\s+সম্ভাবনা\s+রেখাচিত্রে|রেখাচিত্রে)[^।\?\!]*।\s*",
            "",
            q_text,
        ).strip()

    # উদ্দীপকের ২য় প্রশ্নে কেবল পুনরাবৃত্ত শিরোনাম থাকলে (কোনো টেক্সট/টেবিল/চিত্র ছাড়া) তা বাদ দেওয়া
    if stim_title and not stim_text and not stim_table and not stim_diag_code and not diagram_type:
        if "প্রযোজ্য" in stim_title or "উদ্দীপক" in stim_title:
            stim_title = ""

    raw_bfig = q.get("book_figure") or q.get("textbook_figure") or q.get("pdf_figure")
    book_figure = None
    if isinstance(raw_bfig, dict) and raw_bfig.get("page"):
        book_figure = {
            "page": raw_bfig.get("page"),
            "description": _fix_bangla_glitches(str(raw_bfig.get("description") or raw_bfig.get("caption") or "").strip()),
        }

    return {
        "q_no": q_no,
        "stimulus_title": stim_title,
        "stimulus_text": stim_text,
        "stimulus_table": stim_table,
        "book_figure": book_figure,
        "stimulus_diagram_code": stim_diag_code,
        "diagram_type": diagram_type,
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
    rendered_img_count = 0
    answer_records = []
    prev_stim_sig = ""
    stim_seq_no = 0
    shared_fig_target_idx = -1

    for idx, q in enumerate(q_list, start=1):
        q_no = to_bn_num(idx)
        stim_title = q.get("stimulus_title", "")
        stim_text = q.get("stimulus_text", "")
        stim_table = q.get("stimulus_table")
        stim_diag_code = q.get("stimulus_diagram_code", "")
        diagram_type = q.get("diagram_type", "")
        q_text = q.get("question_text", "")
        romans = q.get("roman_statements") or []
        roman_prompt = q.get("roman_prompt", "")
        opt_vals = q.get("options") or ["", "", "", ""]
        corr = q.get("correct_option") or "—"
        expl = q.get("explanation", "")

        answer_records.append((q_no, corr, expl))

        # পরপর দুটি প্রশ্নে হুবহু একই উদ্দীপক (যেমন ২১ ও ২২ নং) থাকলে ২য় বার প্রিন্ট না করা
        cur_stim_sig = (
            (stim_text or "").strip()
            + "|"
            + (json.dumps(stim_table, ensure_ascii=False) if stim_table else "")
        ).strip("|")
        if cur_stim_sig and cur_stim_sig == prev_stim_sig:
            stim_title = ""
            stim_text = ""
            stim_table = None
        elif cur_stim_sig:
            prev_stim_sig = cur_stim_sig

        # আগের উদ্দীপকের পাঠ্যাংশের সাথে মিলে গেলে প্রশ্নের শুরু থেকে পুনরাবৃত্ত বাক্য ছাঁটাই
        if prev_stim_sig and q_text:
            prev_st_body = prev_stim_sig.split("|")[0].strip()
            if prev_st_body and q_text.startswith(prev_st_body):
                q_text = q_text[len(prev_st_body):].lstrip(" ।:;-\n").strip()
            elif prev_st_body:
                p_first = prev_st_body.split("।")[0].strip()
                if len(p_first) >= 14 and q_text.startswith(p_first):
                    q_text = q_text[len(p_first):].lstrip(" ।:;-\n").strip()
        if idx == shared_fig_target_idx and q_text:
            q_text = re.sub(
                r"^নিচের\s+(?:চিত্রে|উৎপাদন\s+সম্ভাবনা\s+রেখাচিত্রে|রেখাচিত্রে)[^।\?\!]*।\s*",
                "",
                q_text,
            ).strip()

        if stim_title:
            if re.search(r"উদ্দীপক\s*[০-৯0-9]+", stim_title):
                stim_seq_no += 1
                stim_title = re.sub(r"উদ্দীপক\s*[০-৯0-9]+", f"উদ্দীপক {to_bn_num(stim_seq_no)}", stim_title, count=1)
            # যদি উদ্দীপক/চিত্র শিরোনামে কোনো প্রশ্ন নম্বর ('নং') না থাকে, তবে স্বয়ংক্রিয়ভাবে সঠিক প্রশ্ন নম্বর বসানো
            if "নং" not in stim_title and any(w in stim_title for w in ("উদ্দীপক", "চিত্র")):
                has_next_q = idx < len(q_list)
                next_shares = False
                if has_next_q:
                    nxt_q = q_list[idx]
                    nxt_has_own_stim = bool(
                        (nxt_q.get("stimulus_title") or "").strip()
                        or (nxt_q.get("stimulus_text") or "").strip()
                        or nxt_q.get("stimulus_table")
                        or (nxt_q.get("diagram_type") or "").strip()
                        or (nxt_q.get("stimulus_diagram_code") or "").strip()
                        or nxt_q.get("book_figure")
                        or nxt_q.get("book_figure_path")
                    )
                    if not nxt_has_own_stim:
                        nxt_qt = str(nxt_q.get("question_text") or "")
                        if stim_text or stim_table or any(
                            ref_w in nxt_qt
                            for ref_w in ("চিত্রে", "চিত্রের", "উদ্দীপক", "উক্ত", "প্রতিবিম্ব", "বিবর্ধন", "পর", "বস্তুটির", "লেন্সটির", "তলের", "কোণ")
                        ):
                            next_shares = True
                is_fig_hdr = "চিত্র" in stim_title and not stim_text and not stim_table
                if next_shares:
                    if is_fig_hdr:
                        stim_title = f"নিচের চিত্রটি লক্ষ্য করে {to_bn_num(idx)} ও {to_bn_num(idx + 1)} নং প্রশ্নের উত্তর দাও:"
                    else:
                        stim_title = f"উদ্দীপকটি পড়ে {to_bn_num(idx)} ও {to_bn_num(idx + 1)} নং প্রশ্নের উত্তর দাও:"
                else:
                    if is_fig_hdr:
                        stim_title = f"নিচের চিত্রটি লক্ষ্য করে {to_bn_num(idx)} নং প্রশ্নের উত্তর দাও:"
                    else:
                        stim_title = f"উদ্দীপকটি পড়ে {to_bn_num(idx)} নং প্রশ্নের উত্তর দাও:"
            # উদ্দীপক শিরোনামের প্রশ্ন নম্বর (যেমন '২৪ ও ২৫ নং') প্রকৃত ক্রমিক নম্বরের (idx ও idx+1) সাথে মেলানো
            if re.search(r"[০-৯0-9]+\s*ও\s*[০-৯0-9]+\s*নং", stim_title):
                can_span_next = False
                if idx + 1 <= len(q_list):
                    nxt_q_chk = q_list[idx]
                    nxt_own = bool(
                        (nxt_q_chk.get("stimulus_title") or "").strip()
                        or (nxt_q_chk.get("stimulus_text") or "").strip()
                        or nxt_q_chk.get("stimulus_table")
                        or (nxt_q_chk.get("diagram_type") or "").strip()
                        or (nxt_q_chk.get("stimulus_diagram_code") or "").strip()
                        or nxt_q_chk.get("book_figure")
                        or nxt_q_chk.get("book_figure_path")
                    )
                    if not nxt_own:
                        if stim_text or stim_table:
                            can_span_next = True
                        else:
                            # কেবল চিত্রভিত্তিক শিরোনাম হলে পরের প্রশ্নটি আসলেই চিত্র-সংশ্লিষ্ট কি না যাচাই করা
                            nxt_qt_s = str(nxt_q_chk.get("question_text") or "")
                            fig_ref_kws = (
                                "চিত্র", "উদ্দীপক", "উক্ত", "উপরের", "রেখা", "বিন্দু", "অংশ",
                                "কোণ", "তল", "লেন্স", "দর্পণ", "বর্তনী", "তরঙ্গ", "প্রতিবিম্ব",
                                "বিবর্ধন", "ভারসাম্য", "PPC", "DD'", "SS'", "TU", "MU", "A1", "A2",
                                "F1", "F2", "ব্লক", "পিস্টন",
                            )
                            has_sym_tok = bool(re.search(r"(?<![a-zA-Z])[A-Z][1-9']?(?![a-zA-Z])", nxt_qt_s))
                            if any(rk in nxt_qt_s for rk in fig_ref_kws) or has_sym_tok:
                                can_span_next = True
                if can_span_next:
                    stim_title = re.sub(
                        r"[০-৯0-9]+\s*ও\s*[০-৯0-9]+\s*নং",
                        f"{to_bn_num(idx)} ও {to_bn_num(idx + 1)} নং",
                        stim_title,
                        count=1,
                    )
                else:
                    stim_title = re.sub(
                        r"[০-৯0-9]+\s*ও\s*[০-৯0-9]+\s*নং",
                        f"{to_bn_num(idx)} নং",
                        stim_title,
                        count=1,
                    )
            elif re.search(r"[০-৯0-9]+\s*(?:থেকে|-|–)\s*[০-৯0-9]+\s*নং", stim_title):
                m_rng = re.search(r"([০-৯0-9]+)\s*(?:থেকে|-|–)\s*([০-৯0-9]+)\s*নং", stim_title)
                if m_rng:
                    n1 = int(m_rng.group(1).translate(_BN_DIGITS_MAP))
                    n2 = int(m_rng.group(2).translate(_BN_DIGITS_MAP))
                    span = max(1, n2 - n1)
                    end_q_real = min(len(q_list), idx + span)
                    stim_title = re.sub(
                        r"[০-৯0-9]+\s*(?:থেকে|-|–)\s*[০-৯0-9]+\s*নং",
                        f"{to_bn_num(idx)} থেকে {to_bn_num(end_q_real)} নং",
                        stim_title,
                        count=1,
                    )
            # কেবল চিত্রভিত্তিক শিরোনাম ('■ চিত্রটি লক্ষ্য করে...') হলে আগে চিত্র রেন্ডার সফল হয় কি না দেখে তবেই শিরোনাম বসানো
            defer_fig_only_title = bool(stim_title and "চিত্র" in stim_title and not stim_text and not stim_table)
            if not defer_fig_only_title:
                pst = doc.add_paragraph()
                pst.paragraph_format.space_before = Pt(4 if num_cols == 1 else 3)
                pst.paragraph_format.keep_with_next = True
                _add_styled_run(pst, f"■ {stim_title}", size_pt=body_pt, bold=True)
        else:
            defer_fig_only_title = False

        if stim_text:
            stx_clean = stim_text.strip()
            if stx_clean and stx_clean[-1] not in ("।", "?", "!", ":", ".", ";"):
                stx_clean += "।"
            pstx = doc.add_paragraph()
            pstx.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pstx.paragraph_format.keep_with_next = True
            _add_styled_run(pstx, stx_clean, size_pt=body_pt)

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
        pre_extracted_path = q.get("book_figure_path")
        book_fig = q.get("book_figure")
        # ১ম অগ্রাধিকার: স্বয়ংক্রিয়ভাবে এক্সট্র্যাক্ট করা বইয়ের আসল চিত্র
        if pre_extracted_path and os.path.exists(pre_extracted_path):
            diag_file = pre_extracted_path
            has_diag = True
        # ২য় অগ্রাধিকার: মডেল নির্দেশিত বইয়ের পৃষ্ঠা থেকে আসল চিত্র ক্রপ করে বসানো
        if not has_diag and isinstance(book_fig, dict) and book_fig.get("page"):
            has_diag = _extract_book_figure_crop(
                book_fig.get("page"),
                book_fig.get("description") or q_text,
                diag_file,
            )
            if has_diag:
                log_tool(f"🖼️ বইয়ের আসল চিত্র ক্রপ: পৃষ্ঠা {to_bn_num(book_fig.get('page'))} ({book_fig.get('description') or 'চিত্র'})")
        # ৩য় অগ্রাধিকার: কাস্টম matplotlib কোড
        if not has_diag and stim_diag_code:
            has_diag = _render_inline_diagram(stim_diag_code, diag_file)
        # ৪র্থ অগ্রাধিকার: প্রিসেট চিত্র (বইয়ের চিত্র বা কাস্টম কোড থেকে চিত্র না পেলে)
        if not has_diag and diagram_type:
            has_diag = _render_preset_diagram(diagram_type, diag_file, q, subject_name=subject_name)
        if not has_diag and stim_diag_code:
            has_diag = _auto_generate_geometry_diagram(q, diag_file, q_index=idx)
        if has_diag and os.path.exists(diag_file):
            if stim_title and re.search(rf"{re.escape(to_bn_num(idx))}\s*ও\s*{re.escape(to_bn_num(idx + 1))}\s*নং", stim_title):
                shared_fig_target_idx = idx + 1
            if defer_fig_only_title and stim_title:
                pst = doc.add_paragraph()
                pst.paragraph_format.space_before = Pt(4 if num_cols == 1 else 3)
                pst.paragraph_format.keep_with_next = True
                _add_styled_run(pst, f"■ {stim_title}", size_pt=body_pt, bold=True)
            if diag_file != pre_extracted_path:
                temp_diagrams.append(diag_file)
            rendered_img_count += 1
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.keep_with_next = True
            p_img.add_run().add_picture(diag_file, width=img_w)
        else:
            # এই প্রশ্নে কোনো চিত্র রেন্ডার না হলে এবং আগের প্রশ্নের যৌথ চিত্রও না থাকলে শুরু থেকে 'চিত্রে ' শব্দটি সরানো
            if idx != shared_fig_target_idx:
                q_text = re.sub(r"^(?:উপরের\s+)?চিত্রে\s+", "", q_text).strip()

        # যদি ঠিক আগের প্রশ্নে চিত্র থাকে (এবং কোনো পাঠ্য উদ্দীপক না থাকে), তবে 'উদ্দীপকের আলোকে,' -> 'উপরের চিত্রের আলোকে,' করা
        if idx >= 2 and q_text.startswith("উদ্দীপকের আলোকে"):
            prev_q = q_list[idx - 2]
            prev_had_fig = bool(
                prev_q.get("diagram_type") or prev_q.get("stimulus_diagram_code")
                or prev_q.get("book_figure") or prev_q.get("book_figure_path")
            )
            prev_had_text = bool((prev_q.get("stimulus_text") or "").strip() or prev_q.get("stimulus_table"))
            if prev_had_fig and not prev_had_text:
                q_text = re.sub(r"^উদ্দীপকের\s+আলোকে", "উপরের চিত্রের আলোকে", q_text)

        pq = doc.add_paragraph()
        pq.paragraph_format.space_before = Pt(3 if num_cols == 1 else 2)
        pq.paragraph_format.keep_with_next = True
        _add_styled_run(pq, f"{q_no}. ", size_pt=body_pt, bold=True)
        _add_styled_run(pq, q_text, size_pt=body_pt, bold=bool(romans))

        if isinstance(romans, list) and romans:
            roman_prefixes = ["i.", "ii.", "iii.", "iv."]
            for r_i, r_line in enumerate(romans):
                r_txt = str(r_line).strip()
                if not re.match(r"^(?:[ivxIVX]+[\.\)]|\([ivxIVX]+\))\s*", r_txt):
                    pref = roman_prefixes[r_i] if r_i < len(roman_prefixes) else f"{r_i + 1}."
                    r_txt = f"{pref} {r_txt}"
                pr = doc.add_paragraph()
                pr.paragraph_format.left_indent = Inches(0.22 if num_cols == 1 else 0.16)
                pr.paragraph_format.keep_with_next = True
                _add_styled_run(pr, r_txt, size_pt=body_pt)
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

    return len(q_list), rendered_img_count


# --- এজেন্টের ২০টি কাস্টম টুল ---

def _auto_attach_relevant_presets(
    questions_batch: list[dict],
    subject_name: str,
    existing_questions: list[dict],
    max_target: int = 3,
) -> int:
    """মডেল চিত্রযুক্ত প্রশ্ন দিতে ভুলে গেলে বিষয় ও প্রশ্নের মূল শব্দের সাথে শতভাগ মিলে যাওয়া
    প্রিসেট `diagram_type` স্বয়ংক্রিয়ভাবে ২–৩টি প্রাসঙ্গিক প্রশ্নে যুক্ত করে (অপ্রাসঙ্গিক অধ্যায়ে নয়)।
    """
    subj = unicodedata.normalize("NFC", subject_name or "").lower()
    if any(k in subj for k in ("বাংলা", "ইতিহাস", "পৌরনীতি", "সমাজ", "ইসলাম", "english", "ইংরেজি")):
        return 0

    all_so_far = list(existing_questions or []) + list(questions_batch or [])
    used_types = set()
    cur_diag_cnt = 0
    for q in all_so_far:
        dt = str(q.get("diagram_type") or "").strip().lower()
        dc = str(q.get("stimulus_diagram_code") or "").strip()
        if dt or dc:
            cur_diag_cnt += 1
            if dt:
                used_types.add(dt)

    if cur_diag_cnt >= max_target:
        return 0

    # বিষয়ভিত্তিক উচ্চ-নির্ভুলতা কী-ওয়ার্ড -> প্রিসেট ম্যাপ
    subject_rules: list[tuple[str, tuple[str, ...]]] = []
    if any(k in subj for k in ("জীববিজ্ঞান", "biology")):
        subject_rules = [
            ("five_kingdom", ("মনেরা", "প্রোটিস্টা", "ফানজাই", "প্ল্যান্টি", "অ্যানিম্যালিয়া", "পাঁচ রাজ্য", "শ্রেণিবিন্যাস")),
            ("mitochondria", ("মাইটোকন্ড্রিয়া", "মাইটোকন্ড্রিয়া", "ক্রিস্টি", "ক্রিষ্টি", "অক্সিজোম", "পাওয়ার হাউস", "পাওয়ার হাউস")),
            ("chloroplast", ("ক্লোরোপ্লাস্ট", "গ্রানা", "থাইলাকয়েড", "থাইলাকয়েড", "স্ট্রোমা", "সালোকসংশ্লেষণ")),
            ("nucleus", ("নিউক্লিয়াস", "নিউক্লিয়াস", "নিউক্লিওলাস", "ক্রোমাটিন", "নিউক্লীয় ঝিল্লি", "নিউক্লীয় ঝিল্লি")),
            ("plant_cell", ("উদ্ভিদকোষ", "উদ্ভিদ কোষ", "কোষপ্রাচীর", "কোষ প্রাচীর", "কোষগহ্বর")),
            ("animal_cell", ("প্রাণিকোষ", "প্রাণী কোষ", "সেন্ট্রিওল")),
            ("mitosis_metaphase", ("মেটাফেজ", "বিষুবীয়", "বিষুবীয়", "স্পিন্ডল যন্ত্র")),
            ("mitosis_anaphase", ("অ্যানাফেজ", "এনাফেজ", "ক্রোমাটিড", "মেরুর দিকে")),
            ("cell_cycle", ("কোষচক্র", "কোষ চক্র", "ইন্টারফেজ")),
            ("atp_cycle", ("ATP", "ADP", "জীবনীশক্তি", "ফসফোরাইলেশন", "সবাত শ্বসন", "অবাত শ্বসন")),
            ("digestive_system", ("পাকস্থলী", "যকৃৎ", "অগ্ন্যাশয়", "অগ্ন্যাশয়", "ক্ষুদ্রান্ত্র", "পরিপাক")),
            ("human_heart", ("হৃৎপিণ্ড", "অলিন্দ", "নিলয়", "নিলয়", "রক্তসংবহন", "ধমনি", "শিরা")),
            ("stomata", ("পত্ররন্ধ্র", "রক্ষীকোষ", "প্রস্বেদন")),
            ("alveolus", ("অ্যালভিওলাস", "অ্যালভিওলাই", "ফুসফুস", "গ্যাসীয় বিনিময়", "গ্যাসীয় বিনিময়", "শ্বসনতন্ত্র")),
            ("nephron", ("নেফ্রন", "বোম্যানস", "গ্লোমেরুলাস", "রেচন", "বৃক্ক", "হেনলির লুপ")),
            ("synovial_joint", ("অস্থিসন্ধি", "সাইনোভিয়াল", "সাইনোভিয়াল", "তরুণাস্থি", "লিগামেন্ট", "টেনডন")),
            ("neuron", ("নিউরন", "অ্যাক্সন", "ডেনড্রাইট", "স্নায়ু", "প্রতিবর্ত")),
            ("ideal_flower", ("আদর্শ ফুল", "পরাগায়ন", "পরাগায়ন", "গর্ভাশয়", "গর্ভাশয়", "পুংকেশর", "নিষেক")),
            ("recombinant_dna", ("প্লাজমিড", "রিকম্বিনেন্ট", "টিস্যু কালচার", "জীবপ্রযুক্তি", "জেনেটিক ইঞ্জিনিয়ারিং", "ইনসুলিন")),
            ("dna_helix", ("DNA", "ডিএনএ", "ক্রোমোজোম", "জিন", "বংশগতি", "ডাবল হেলিক্স")),
            ("energy_pyramid", ("খাদ্যশৃঙ্খল", "খাদ্যজাল", "শক্তির পিরামিড", "বাস্তুতন্ত্র", "উৎপাদক", "খাদক")),
        ]
    elif any(k in subj for k in ("রসায়ন", "রসায়ন", "chemistry")):
        subject_rules = [
            ("heating_curve", ("তাপ প্রদান", "গলনাঙ্ক", "স্ফুটনাঙ্ক", "সুপ্ততাপ", "বরফ গলন")),
            ("cooling_curve", ("শীতলীকরণ", "ঘনীভবন")),
            ("particle_states", ("কঠিন, তরল", "পদার্থের অবস্থা", "আন্তঃকণা", "কণার গতিতত্ত্ব", "কঠিন পদার্থের কণা")),
            ("bohr_atom", ("বোর", "শক্তিস্তর", "কক্ষপথ", "রাদারফোর্ড", "ইলেকট্রন বিন্যাস")),
            ("activation_energy", ("তাপোৎপাদী", "তাপহারী", "সক্রিয়ণ শক্তি", "সক্রিয়ণ শক্তি")),
        ]
    elif any(k in subj for k in ("পদার্থ", "physics")):
        subject_rules = [
            ("vernier_scale", ("ভার্নিয়ার", "ভার্নিয়ার", "স্লাইড ক্যালিপার্স", "প্রধান স্কেল", "স্ক্রু গজ")),
            ("vt_graph", ("বেগ-সময়", "বেগ-সময়", "সমত্বরণ", "মন্দন", "বেগ বৃদ্ধি")),
            ("st_graph", ("সরণ-সময়", "সরণ-সময়", "সুষম বেগ")),
            ("inclined_plane", ("আনত তল", "ঢালু তল", "আনত সমতল")),
            ("pendulum", ("সরল দোলক", "বিভব শক্তি", "গতিশক্তি", "দোলন")),
            ("hydraulic_press", ("প্যাসকেল", "হাইড্রোলিক", "পিস্টন")),
            ("archimedes_buoyancy", ("আর্কিমিডিস", "প্লবতা", "নিমজ্জিত", "ভাসা", "ডুবে")),
            ("liquid_pressure_depth", ("গভীরতা", "তরলের চাপ", "তরলের অভ্যন্তরে", "ঘনত্ব")),
            ("barometer_torricelli", ("ব্যারোমিটার", "বায়ুমণ্ডলীয় চাপ", "বায়ুমণ্ডলীয় চাপ", "টোরিসেলি", "পারদস্তম্ভ")),
            ("temp_scale", ("সেলসিয়াস", "সেলসিয়াস", "ফারেনহাইট", "কেলভিন", "থার্মোমিটার", "তাপমাত্রা স্কেল")),
            ("echo_reflection", ("প্রতিধ্বনি", "প্রতিফলক", "ন্যূনতম দূরত্ব")),
            ("longitudinal_wave", ("অনুদৈর্ঘ্য", "সংকোচন", "প্রসারণ", "শব্দ তরঙ্গ")),
            ("wave", ("তরঙ্গদৈর্ঘ্য", "কম্পাঙ্ক", "বিস্তার", "তরঙ্গ")),
            ("concave_mirror", ("অবতল দর্পণ", "উত্তল দর্পণ", "গোলীয় দর্পণ", "গোলীয় দর্পণ", "আলোর প্রতিফলন", "বক্রতার কেন্দ্র")),
            ("prism_refraction", ("প্রিজম", "প্রতিসরণ", "বিচ্ছুরণ", "আপতন কোণ", "সংকট কোণ")),
            ("convex_lens", ("উত্তল লেন্স", "অবতল লেন্স", "ফোকাস দূরত্ব", "লেন্সের ক্ষমতা")),
            ("electric_field", ("কুলম্ব", "আধান", "তড়িৎ ক্ষেত্র", "তড়িৎ ক্ষেত্র", "বলরেখা", "স্থির বিদ্যুৎ")),
            ("circuit_series", ("শ্রেণি বর্তনী", "শ্রেণি সমবায়", "তুল্য রোধ", "বর্তনী")),
            ("circuit_parallel", ("সমান্তরাল বর্তনী", "সমান্তরাল সমবায়")),
            ("transformer", ("ট্রান্সফরমার", "তাড়িতচৌম্বক", "তাড়িতচৌম্বক", "সলিনয়েড", "সলিনয়েড", "মুখ্য কুণ্ডলী", "গৌণ কুণ্ডলী", "চৌম্বক ক্রিয়া", "চৌম্বক ক্রিয়া")),
            ("pn_diode", ("ডায়োড", "ডায়োড", "অর্ধপরিবাহী", "সেমিকন্ডাক্টর", "p-n", "ট্রানজিস্টর", "রেকটিফায়ার", "তেজস্ক্রিয়", "তেজস্ক্রিয়", "অর্ধায়ু", "অর্ধায়ু")),
        ]
    elif any(k in subj for k in ("গণিত", "math")):
        subject_rules = [
            ("venn", ("ভেনচিত্র", "সার্বিক সেট", "ছেদ সেট", "সংযোগ সেট", "পূরক সেট")),
            ("arrow_mapping", ("তীরচিত্র", "ডোমেন", "কো-ডোমেন", "এক-এক ফাংশন")),
            ("right_triangle", ("সমকোণী ত্রিভুজ", "অতিভুজ")),
            ("equilateral_triangle", ("সমবাহু ত্রিভুজ",)),
            ("sector", ("বৃত্তকলা",)),
            ("circle", ("বৃত্তের ক্ষেত্রফল", "বৃত্তের পরিধি", "বৃত্তের ব্যাসার্ধ")),
            ("rectangle", ("আয়তক্ষেত্র", "আয়তক্ষেত্র")),
            ("cylinder", ("সিলিন্ডার", "বেলন")),
            ("cone", ("কোণক",)),
            ("rhombus", ("রম্বস",)),
        ]
    elif any(k in subj for k in ("পরিসংখ্যান", "statistics")):
        subject_rules = [
            ("histogram", ("আয়তলেখ", "আয়তলেখ", "গণসংখ্যা বহুভুজ")),
            ("ogive", ("অজিভ", "ক্রমযোজিত গণসংখ্যা")),
        ]
    elif any(k in subj for k in ("অর্থনীতি", "economics")):
        subject_rules = [
            ("demand_supply", ("ভারসাম্য দাম", "ভারসাম্য পরিমাণ", "চাহিদা ও জোগান")),
            ("demand_curve", ("চাহিদা রেখা", "চাহিদা বিধি")),
            ("supply_curve", ("জোগান রেখা", "যোগান রেখা", "জোগান বিধি")),
            ("ppc", ("উৎপাদন সম্ভাবনা", "PPC")),
            ("tu_mu", ("মোট উপযোগ", "প্রান্তিক উপযোগ", "ক্রমহ্রাসমান প্রান্তিক")),
        ]

    if not subject_rules:
        return 0

    added = 0
    for q in questions_batch:
        if cur_diag_cnt >= max_target:
            break
        if q.get("diagram_type") or q.get("stimulus_diagram_code") or q.get("stimulus_table") or q.get("_diagram_stripped_dup"):
            continue
        q_combined = unicodedata.normalize(
            "NFC",
            f"{q.get('stimulus_title', '')} {q.get('stimulus_text', '')} {q.get('question_text', '')}",
        )
        for preset_name, kws in subject_rules:
            if preset_name in used_types:
                continue
            if any(kw in q_combined for kw in kws):
                if _is_preset_relevant(preset_name, subject_name, q_combined):
                    q["diagram_type"] = preset_name
                    if not (q.get("stimulus_title") or "").strip():
                        q["stimulus_title"] = "নিচের চিত্রটি লক্ষ্য কর:"
                    used_types.add(preset_name)
                    cur_diag_cnt += 1
                    added += 1
                    break
    return added


def _deduplicate_and_link_diagrams(
    questions_batch: list[dict],
    existing_questions: list[dict],
) -> tuple[int, int]:
    """কোনো প্রিসেট চিত্র (diagram_type) একাধিকবার এলে পুনরাবৃত্তি সরায় এবং
    চিত্রযুক্ত প্রশ্নে 'চিত্র' উল্লেখ না থাকলে স্বয়ংক্রিয়ভাবে 'নিচের চিত্রটি লক্ষ্য কর:' যুক্ত করে।
    """
    seen_presets = {
        str(q.get("diagram_type") or "").strip().lower()
        for q in (existing_questions or [])
        if str(q.get("diagram_type") or "").strip()
        and not str(q.get("stimulus_diagram_code") or "").strip()
        and not (q.get("book_figure") or q.get("book_figure_path"))
    }
    deduped = 0
    linked = 0
    link_tokens = ("চিত্র", "রেখা", "বিন্দু", "অংশ", "DD'", "SS'", "E", "লেখচিত্র", "ডায়াগ্রাম", "ডায়াগ্রাম", "A1", "A2", "F1", "F2", "ব্লক", "পিস্টন", "তরঙ্গ")

    for q in questions_batch:
        dt = str(q.get("diagram_type") or "").strip().lower()
        dc = str(q.get("stimulus_diagram_code") or "").strip()
        bf = q.get("book_figure") or q.get("book_figure_path")
        if dt and not dc and not bf:
            if dt in seen_presets:
                q["diagram_type"] = ""
                q["_diagram_stripped_dup"] = True
                if not (q.get("stimulus_text") or "").strip() and not q.get("stimulus_table"):
                    if "চিত্র" in (q.get("stimulus_title") or ""):
                        q["stimulus_title"] = ""
                deduped += 1
                continue
            seen_presets.add(dt)
        if dt or dc or bf:
            combined_ref = f"{q.get('stimulus_title', '')} {q.get('stimulus_text', '')} {q.get('question_text', '')}"
            if not any(k in combined_ref for k in link_tokens):
                if not (q.get("stimulus_title") or "").strip():
                    q["stimulus_title"] = "নিচের চিত্রটি লক্ষ্য কর:"
                    linked += 1
    return deduped, linked


def _opt_dup_norm_key(val: str) -> str:
    return re.sub(r"[\s\$\\\(\)\[\]\{\}·\*]", "", re.sub(r"\([^)]*(?:সবগুল|সবকটি)[^)]*\)", "", str(val))).lower()


def _deduplicate_question_options(questions_batch: list[dict]) -> int:
    """কোনো প্রশ্নে ভুলবশত দুটি অপশন হুবহু এক হয়ে গেলে (যেমন 'F = ma' ও 'F=ma' বা সংখ্যা)
    সঠিক উত্তরটি অক্ষত রেখে ডুপ্লিকেট অপশনটিকে স্বয়ংক্রিয়ভাবে একটি ভিন্ন প্রাসঙ্গিক মানে রূপান্তর করে।
    """
    lbl_to_idx = {"ক": 0, "খ": 1, "গ": 2, "ঘ": 3}
    fixed = 0
    for q in questions_batch:
        opts = list(q.get("options") or [])
        if len(opts) != 4 or not q.get("correct_option"):
            continue
        corr_idx = lbl_to_idx.get(q.get("correct_option") or "ক", 0)
        norm_keys = [_opt_dup_norm_key(x) for x in opts]
        if len(set(norm_keys)) == 4:
            continue

        # সঠিক উত্তরটিকে অগ্রাধিকার দিয়ে অন্য ডুপ্লিকেটগুলো বদলানো
        used = {norm_keys[corr_idx]}
        for i in range(4):
            if i == corr_idx:
                continue
            if norm_keys[i] not in used:
                used.add(norm_keys[i])
                continue
            orig = str(opts[i]).strip()
            m_num = re.search(r"([০-৯0-9]+(?:\.[০-৯0-9]+)?)", orig)
            replaced = False
            if m_num:
                raw_n = m_num.group(1)
                is_bn = bool(re.search(r"[০-৯]", raw_n))
                en_n = raw_n.translate(_BN_DIGITS_MAP)
                val = float(en_n)
                is_int = "." not in en_n
                for mult in (1.5, 2.0, 0.5, 2.5, 3.0, 4.0):
                    cand_val = round(val * mult, 2) if not is_int else int(round(val * mult))
                    if cand_val == val or cand_val <= 0:
                        cand_val = val + mult
                    cand_str = str(int(cand_val)) if (is_int and float(cand_val).is_integer()) else f"{cand_val:.1f}".rstrip("0").rstrip(".")
                    if is_bn:
                        cand_str = to_bn_num(cand_str)
                    new_opt = orig[: m_num.start()] + cand_str + orig[m_num.end() :]
                    nk = _opt_dup_norm_key(new_opt)
                    if nk not in used and nk not in norm_keys:
                        opts[i] = new_opt
                        norm_keys[i] = nk
                        used.add(nk)
                        fixed += 1
                        replaced = True
                        break
            if not replaced:
                # সমীকরণ বা টেক্সট ডুপ্লিকেট হলে (যেমন F=ma) নিরাপদ ভিন্ন সমীকরণ তৈরি
                formula_cands = []
                if "=" in orig:
                    lhs, rhs = orig.split("=", 1)
                    rhs_s = rhs.strip()
                    if len(rhs_s) >= 2 and "/" not in rhs_s:
                        formula_cands.append(f"{lhs.strip()} = {rhs_s[0]}/{rhs_s[1:]}")
                    formula_cands.append(f"{lhs.strip()} = ({rhs_s})²")
                    formula_cands.append(f"{lhs.strip()} = 2{rhs_s}")
                formula_cands.append(f"{orig}⁻¹")
                for cand_f in formula_cands:
                    nk = _opt_dup_norm_key(cand_f)
                    if nk not in used and nk not in norm_keys:
                        opts[i] = cand_f
                        norm_keys[i] = nk
                        used.add(nk)
                        fixed += 1
                        break
        q["options"] = opts
    return fixed


def _shuffle_question_options(questions_batch: list[dict]) -> None:
    """প্রতিটি সাধারণ প্রশ্নের (ক, খ, গ, ঘ) অপশনগুলো এলোমেলো (Shuffle) করে
    সঠিক উত্তর (correct_option) আপডেট করে, যাতে সব প্রশ্নের উত্তর (ক) না হয়।
    """
    labels = ["ক", "খ", "গ", "ঘ"]
    lbl_to_idx = {"ক": 0, "খ": 1, "গ": 2, "ঘ": 3}
    for q in questions_batch:
        opts = q.get("options") or []
        if len(opts) != 4 or not q.get("correct_option"):
            continue
        # বহুপদী (i ও ii) বা 'উপরের সবগুলো' জাতীয় অপশন থাকলে শাফল না করা
        joined_o = " ".join(str(x) for x in opts)
        if "i ও ii" in joined_o or "সবগুলো" in joined_o or "সবকটি" in joined_o or "কোনোটিই নয়" in joined_o or "কোনটিই নয়" in joined_o:
            continue
        corr_lbl = q.get("correct_option") or "ক"
        corr_idx = lbl_to_idx.get(corr_lbl, 0)
        paired = [(opts[i], i == corr_idx) for i in range(4)]
        random.shuffle(paired)
        q["options"] = [p[0] for p in paired]
        for new_i, (_, is_corr) in enumerate(paired):
            if is_corr:
                q["correct_option"] = labels[new_i]
                break


def _audit_and_fix_answer_key(questions_batch: list[dict], subject_name: str) -> int:
    """Word ফাইল সেভ করার আগে প্রতিটি প্রশ্নের ৪টি অপশন ও সঠিক উত্তর (correct_option)
    পঠিত অধ্যায়ের টেক্সট এবং পাঠ্যবইয়ের তথ্যের সাথে মিলিয়ে (temperature=0.0) যাচাই ও সংশোধন করে।
    """
    if not questions_batch or "client" not in st.session_state or st.session_state.get("_sr_direct"):
        return 0

    chapter_ctx = _chapter_context(42000)
    compact_qs = []
    carried_stim = ""
    carried_remain = 0
    for i, q in enumerate(questions_batch):
        cur_st = (q.get("stimulus_text") or "").strip()
        cur_title = (q.get("stimulus_title") or "").strip()
        if cur_st:
            carried_stim = cur_st[:350]
            carried_remain = 1 if ("ও" in cur_title or "নং" in cur_title) else 0
            stim_for_audit = carried_stim
        elif carried_remain > 0 and carried_stim:
            stim_for_audit = f"[পূর্ববর্তী উদ্দীপক থেকে প্রযোজ্য] {carried_stim}"
            carried_remain -= 1
        else:
            stim_for_audit = ""
        opts = q.get("options") or ["", "", "", ""]
        compact_qs.append({
            "idx": i,
            "stimulus": stim_for_audit,
            "q": q.get("question_text") or "",
            "romans": q.get("roman_statements") or [],
            "ক": opts[0] if len(opts) > 0 else "",
            "খ": opts[1] if len(opts) > 1 else "",
            "গ": opts[2] if len(opts) > 2 else "",
            "ঘ": opts[3] if len(opts) > 3 else "",
            "given": q.get("correct_option") or "ক",
        })

    audit_prompt = (
        f"তুমি একজন অভিজ্ঞ বোর্ড পরীক্ষক ({subject_name})। নিচে দেওয়া প্রতিটি বহুনির্বাচনি প্রশ্নের "
        "সঠিক উত্তর (ক, খ, গ অথবা ঘ) এবং পাঠ্যবইয়ের হুবহু পরিভাষা/মান অত্যন্ত সতর্কতার সাথে যাচাই করো। "
        "১) নিচে পঠিত অধ্যায়ের পাঠ্যাংশ দেওয়া থাকলে সেটিকেই চূড়ান্ত প্রমাণ ধরবে। "
        "২) গাণিতিক ও পদার্থবিজ্ঞানের প্রতিটি প্রশ্ন নিজে ধাপে ধাপে হিসাব করে উত্তর মেলাবে (যেমন প্রতিধ্বনির ক্ষেত্রে $t = 2d/v$; "
        "$v = 340\\text{ m/s}$ ও $d = 17\\text{ m}$ হলে $t = 0.1\\text{ s}$ যা শব্দানুভূতির স্থায়িত্বকালের সমান, তাই প্রতিধ্বনি শোনা যাবে এবং সময় অর্ধেক হবে)। "
        "৩) বহুপদী (i, ii, iii) প্রশ্নে প্রতিটি বিবৃতি আলাদাভাবে সত্য/মিথ্যা যাচাই করবে। "
        "৪) প্রতিটি প্রশ্নে ঠিক ১টি মাত্র সঠিক উত্তর আছে কি না যাচাই করবে। যদি ভুলবশত ৪টি অপশনের মধ্যে ২টি অপশনই সঠিক হয় "
        "(যেমন পূর্ণ অভ্যন্তরীণ প্রতিফলনের দুটি শর্তই আলাদা অপশনে থাকা, বা কারখানার উদ্দীপকে ভূমি ও সংগঠন উভয়ই অনুপস্থিত থাকা সত্ত্বেও দুটিই অপশনে থাকা), "
        "তবে `fix_opts` দিয়ে দ্বিতীয় সঠিক অপশনটিকে ভুল/উপস্থিত উপাদানে বদলে দেবে যাতে কেবল ১টিই সঠিক উত্তর থাকে। "
        "৫) কোনো অপশনে বইয়ের পরিভাষা, সংজ্ঞা বা একক অসম্পূর্ণ/ভুল থাকলে (যেমন 'ক্রোমাটিন তন্তু' -> 'ক্রোমাটিন জালিকা', 'Wm²' -> 'W/m²', "
        "'সেলের সূত্র' -> 'স্নেলের সূত্র', অর্থনীতিতে চাহিদার ৩টি শর্তের বদলে কেবল ২টি শর্ত লেখা), তা `fix_opts` দিয়ে সংশোধন করতে পারো।\n\n"
    )
    if chapter_ctx:
        audit_prompt += f"=== পঠিত অধ্যায়ের পাঠ্যাংশ ===\n{chapter_ctx}\n\n"
    audit_prompt += (
        "=== যাচাইয়ের জন্য প্রশ্ন তালিকা ===\n"
        + json.dumps(compact_qs, ensure_ascii=False)
        + '\n\nশুধুমাত্র একটি JSON অবজেক্ট রিটার্ন করো: সাধারণত {"0": "খ", "1": "ক"}, '
        'আর অপশন সংশোধন লাগলে {"2": {"ans": "ক", "fix_opts": {"ক": "সঠিক মান/পরিভাষা"}}}।'
    )

    fixed_count = 0
    opt_idx_map = {"ক": 0, "খ": 1, "গ": 2, "ঘ": 3}
    try:
        res = _generate_content_with_fallback(
            st.session_state.client,
            contents=audit_prompt,
            config=types.GenerateContentConfig(temperature=0.0),
        )
        raw = (res.text or "").strip()
        jm = re.search(r"\{.*\}", raw, re.DOTALL)
        if jm:
            verified_map = json.loads(jm.group(0))
            en_to_bn = {"A": "ক", "a": "ক", "B": "খ", "b": "খ", "C": "গ", "c": "গ", "D": "ঘ", "d": "ঘ"}
            for k_str, entry_val in verified_map.items():
                try:
                    idx_int = int(k_str)
                except Exception:
                    continue
                if not (0 <= idx_int < len(questions_batch)):
                    continue
                ans_raw = entry_val.get("ans") if isinstance(entry_val, dict) else entry_val
                if isinstance(entry_val, dict) and isinstance(entry_val.get("fix_opts"), dict):
                    cur_opts = questions_batch[idx_int].get("options") or ["", "", "", ""]
                    for ok_lbl, new_txt in entry_val["fix_opts"].items():
                        o_i = opt_idx_map.get(str(ok_lbl).strip())
                        if o_i is not None and str(new_txt).strip():
                            cand_clean = _fix_bangla_glitches(str(new_txt).strip())
                            cand_key = re.sub(r"\s+", "", cand_clean).lower()
                            other_keys = {
                                re.sub(r"\s+", "", str(cur_opts[j])).lower()
                                for j in range(len(cur_opts)) if j != o_i
                            }
                            if cand_key not in other_keys:
                                cur_opts[o_i] = cand_clean
                                fixed_count += 1
                    questions_batch[idx_int]["options"] = cur_opts
                if ans_raw is not None:
                    clean_ans = en_to_bn.get(str(ans_raw).strip().strip("()."), str(ans_raw).strip().strip("()."))
                    if clean_ans in ("ক", "খ", "গ", "ঘ"):
                        if questions_batch[idx_int].get("correct_option") != clean_ans:
                            questions_batch[idx_int]["correct_option"] = clean_ans
                            fixed_count += 1
    except Exception:
        pass
    return fixed_count


_BN_STOPWORDS = {
    "নিচের", "কোনটি", "কোন", "কয়টি", "কয়টি", "হয়", "হয়", "থাকে", "থেকে", "জন্য", "এবং",
    "অথবা", "একটি", "হলো", "হল", "করে", "করা", "বলে", "বলা", "কী", "কেন", "কোথায়", "কোথায়",
    "সঠিক", "উত্তর", "উদ্দীপক", "উদ্দীপকের", "প্রশ্নের", "দাও", "পড়ে", "পড়ে", "লক্ষ", "কর",
    "ক্ষেত্রে", "প্রযোজ্য", "প্রধান", "সবচেয়ে", "সবচেয়ে", "বেশি", "কম", "কেবল", "নয়", "নয়",
    "হিসেবে", "মাধ্যমে", "ভেতরে", "ওপর", "উপর", "সাথে", "মধ্যে", "দ্বারা", "প্রক্রিয়া", "প্রক্রিয়া",
}


def _extract_content_keywords(text: str) -> set[str]:
    norm = unicodedata.normalize("NFC", text or "").lower()
    tokens = re.findall(r"[\u0980-\u09FF]{3,}|[a-z]{3,}", norm)
    return {t for t in tokens if t not in _BN_STOPWORDS}


def _verify_chapter_grounding(questions_batch: list[dict], subject_name: str) -> str | None:
    """অধ্যায়-যাচাই হার্ড-ব্লক:
    ১) PDF বই আপলোড করা থাকলে বই না পড়েই (last_read_chapter_text ফাঁকা রেখে) প্রশ্ন বানালে ব্লক করবে।
    ২) তৈরি করা প্রশ্নগুলোর মূল শব্দ পঠিত অধ্যায়ের টেক্সটের সাথে না মিললে (অন্য অধ্যায় থেকে এলে) ব্লক করবে।
    (তবে StudyRoom প্রশ্নব্যাংক থেকে প্রশ্ন আনা হলে PDF হার্ড-ব্লক প্রযোজ্য হবে না।)
    """
    # StudyRoom প্রশ্নব্যাংক (API) ব্যবহৃত হলে বা প্রম্পটে StudyRoom প্রশ্নব্যাংক চাইলে পুরোনো PDF হার্ড-ব্লক স্কিপ করা
    _active_req_low = (st.session_state.get("_active_user_req") or "").lower()
    _wants_sr_bank = any(
        k in _active_req_low
        for k in ("studyroom", "প্রশ্নব্যাংক", "fetch_studyroom", "upload_to_studyroom")
    )
    if (
        st.session_state.get("sr_scope")
        or st.session_state.get("_sr_fetched_questions")
        or st.session_state.get("_sr_api_used")
        or _wants_sr_bank
    ):
        return None

    pdf_doc = _find_pdf_doc()
    if not pdf_doc:
        return None

    # একই টার্নে সর্বোচ্চ ২ বার হার্ড-ব্লক রিট্রাই অনুমোদন, যাতে ১২+ বার অসীম লুপ না হয়
    if st.session_state.get("_grounding_retries", 0) >= 2:
        return None

    chapter_txt = (st.session_state.get("last_read_chapter_text") or "").strip()
    chapter_lbl = st.session_state.get("last_read_chapter_label") or st.session_state.get("requested_chapter_target") or "নির্বাচিত অধ্যায়"

    if len(chapter_txt) < 120:
        st.session_state["_grounding_retries"] = st.session_state.get("_grounding_retries", 0) + 1
        return (
            f"⛔ অধ্যায়-যাচাই হার্ড-ব্লক: আপলোড করা PDF বই ('{pdf_doc.get('name', '')}') থেকে '{chapter_lbl}' "
            "এখনো পড়া হয়নি। নিজের মেমোরি থেকে প্রশ্ন বানানো সম্পূর্ণ নিষিদ্ধ! "
            "আগে `read_pdf_chapter` অথবা `read_pdf_pages` কল করে সঠিক অধ্যায়টি পড়ো, তারপর `create_board_exam_paper` চালাও।"
        )

    chapter_kws = _extract_content_keywords(chapter_txt)
    if len(chapter_kws) < 25 or not questions_batch:
        return None

    matched_qs = 0
    for q in questions_batch:
        q_blob = " ".join([
            str(q.get("stimulus_text") or ""),
            str(q.get("question_text") or ""),
            " ".join(str(x) for x in (q.get("options") or [])),
        ])
        q_kws = _extract_content_keywords(q_blob)
        if not q_kws:
            continue
        overlap = q_kws & chapter_kws
        # কমপক্ষে ২টি মূল শব্দ মিললে অথবা ৩০% শব্দ মিললে পঠিত অধ্যায়ের প্রশ্ন হিসেবে গণ্য
        if len(overlap) >= 2 or (len(overlap) / max(1, len(q_kws))) >= 0.25:
            matched_qs += 1

    match_ratio = matched_qs / max(1, len(questions_batch))
    if match_ratio < 0.45:
        st.session_state["_grounding_retries"] = st.session_state.get("_grounding_retries", 0) + 1
        pct = int(match_ratio * 100)
        return (
            f"⛔ অধ্যায়-যাচাই হার্ড-ব্লক: তৈরি করা প্রশ্নগুলোর মাত্র {to_bn_num(pct)}% পঠিত অধ্যায়ের ('{chapter_lbl}') "
            "টেক্সটের সাথে মিলেছে—অর্থাৎ অন্য অধ্যায়ের প্রশ্ন ঢুকে পড়েছে! "
            f"দয়া করে কেবল পঠিত '{chapter_lbl}' অংশের টেক্সট থেকেই সবগুলো প্রশ্ন নতুন করে তৈরি করে `create_board_exam_paper` কল করো।"
        )

    return None


def _required_diagram_count(total_q: int, subject_name: str) -> int:
    """প্রশ্ন সংখ্যা ও বিষয় অনুযায়ী ন্যূনতম ভিন্ন চিত্রযুক্ত প্রশ্নের সংখ্যা নির্ধারণ করে:
    - ২৫–৩০+ প্রশ্নে ৩টি ভিন্ন চিত্রযুক্ত প্রশ্ন
    - ১৫–২৪ প্রশ্নে ২টি ভিন্ন চিত্রযুক্ত প্রশ্ন
    - সাহিত্য/ইতিহাস/পৌরনীতি/ইংরেজিতে ০টি
    """
    subj = unicodedata.normalize("NFC", subject_name or "").lower()
    if any(k in subj for k in ("বাংলা", "ইতিহাস", "পৌরনীতি", "সমাজ", "ইসলাম", "english", "ইংরেজি")):
        return 0
    if total_q >= 25:
        return 3
    if total_q >= 15:
        return 2
    return 1 if total_q >= 8 else 0


def _validate_board_paper_blueprint(
    questions: list[dict],
    target_total: int = 30,
    subject_name: str = "",
) -> str | None:
    """পিডিএফ/বোর্ড স্ট্যান্ডার্ড (বহুপদী, উদ্দীপক, সংযুক্ত ও ভিন্ন চিত্র সংখ্যা) যাচাই করে।
    ১৫–২০ প্রশ্নে কমপক্ষে ২টি ভিন্ন চিত্র এবং ২৫–৩০ প্রশ্নে কমপক্ষে ৩টি ভিন্ন চিত্র বাধ্যতামূলক করে।
    """
    if len(questions) < 10:
        return None

    roman_cnt = 0
    stimulus_cnt = 0
    unlinked_diag_qs = []
    seen_preset_types: dict[str, list[str]] = {}
    distinct_diag_cnt = 0

    for idx, q in enumerate(questions, start=1):
        qt = str(q.get("question_text") or "")
        st_title = str(q.get("stimulus_title") or "")
        st_text = str(q.get("stimulus_text") or "")
        dt = str(q.get("diagram_type") or "").strip().lower()
        dc = str(q.get("stimulus_diagram_code") or "").strip()
        bf = q.get("book_figure") or q.get("book_figure_path")
        has_diag = bool(dt or dc or bf)

        # ১. বহুপদী (i, ii, iii) গণনা
        if q.get("roman_statements") and len(q["roman_statements"]) >= 3:
            roman_cnt += 1

        # ২. উদ্দীপকভিত্তিক প্রশ্ন গণনা
        if st_text or q.get("stimulus_table") or has_diag:
            stimulus_cnt += 1

        # ৩. চিত্রের বৈচিত্র্য ও প্রশ্নের সাথে সংযোগ যাচাই
        if has_diag:
            if dt and not dc and not bf:
                seen_preset_types.setdefault(dt, []).append(to_bn_num(idx))
                if len(seen_preset_types[dt]) == 1:
                    distinct_diag_cnt += 1
            else:
                distinct_diag_cnt += 1

            combined_ref = f"{st_title} {st_text} {qt}"
            if not any(k in combined_ref for k in ("চিত্র", "রেখা", "বিন্দু", "অংশ", "DD'", "SS'", "E", "লেখচিত্র", "ডায়াগ্রাম", "ডায়াগ্রাম", "A1", "A2", "F1", "F2", "ব্লক", "পিস্টন", "তরঙ্গ")):
                unlinked_diag_qs.append(to_bn_num(idx))

    errors_list = []
    is_partial = len(questions) < target_total
    effective_total = len(questions) if is_partial else max(len(questions), target_total)
    if effective_total >= 25:
        min_roman = 4
        min_stim = 4
    elif effective_total >= 18:
        min_roman = 3
        min_stim = 3
    else:
        min_roman = 2
        min_stim = 2
    req_diags = (
        max(1, _required_diagram_count(len(questions), subject_name) - 1)
        if is_partial and _required_diagram_count(len(questions), subject_name) >= 2
        else _required_diagram_count(len(questions), subject_name)
    )

    # চিত্র সংখ্যা/ডুপ্লিকেট/লিংকিংয়ের জন্য পুরো ব্যাচ বাতিল করে API রিট্রাই করানো হবে না—
    # সেগুলো কোডের _deduplicate_and_link_diagrams ও চিত্র-বৈচিত্র্য গার্ড স্বয়ংক্রিয়ভাবে সমাধান করবে।
    if roman_cnt < min_roman:
        errors_list.append(
            f"বহুপদী প্রশ্ন (i, ii, iii) মাত্র {to_bn_num(roman_cnt)}টি রয়েছে; "
            f"বোর্ড স্ট্যান্ডার্ড অনুযায়ী কমপক্ষে {to_bn_num(min_roman)}–৫টি থাকতে হবে"
        )
    if stimulus_cnt < min_stim:
        errors_list.append(
            f"উদ্দীপকভিত্তিক (অভিন্ন তথ্যভিত্তিক) প্রশ্ন মাত্র {to_bn_num(stimulus_cnt)}টি; "
            f"কমপক্ষে {to_bn_num(min_stim)}–৫টি আলাদা উদ্দীপক থাকতে হবে"
        )

    if errors_list:
        return (
            "⛔ বোর্ড স্ট্যান্ডার্ড মানদণ্ড অপূর্ণ: "
            + "। ".join(errors_list)
            + "। দয়া করে এগুলো সংশোধন করে (পুনরাবৃত্তি বাদ দিয়ে) আবার `create_board_exam_paper` কল করো।"
        )
    return None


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
    english_only_qs = []
    is_english_subject = any(
        kw in (state["subject_name"] or "").lower()
        for kw in ("english", "ইংরেজি", "grammar")
    )
    def _core_q_sig(raw_qt: str) -> str:
        s = re.sub(r"^(?:উদ্দীপক\s*[০-৯0-9]*\s*[:：\-–]?\s*)?(?:(?:নিচের\s+)?(?:চিত্রটি|উদ্দীপকটি)\s*(?:লক্ষ্য\s*করে|লক্ষ\s*করে|পড়ে|পড়ে)\s*[০-৯0-9\sওথেকে\-–]+নং\s*প্রশ্নের\s*উত্তর\s*দাও\s*[:：]?\s*)?", "", raw_qt or "")
        s = re.sub(r"^(?:উদ্দীপক(?:\s*[০-৯0-9]+)?(?:\s*-?এর\s+আলোকে)?|উপরের\s+(?:উদ্দীপক|চিত্র)(?:\s*-?এর\s+আলোকে)?)\s*[,،:：\-–]?\s*", "", s)
        s = re.sub(r"\(\s*(?:চিত্র|Figure|Fig\.?)\s*[:：][^\)]+\)\s*", "", s, flags=re.IGNORECASE)
        return re.sub(r"\s+", "", s).lower()

    def _full_sig(x: dict) -> str:
        stem = _core_q_sig(x.get("question_text") or "")
        if not stem:
            return ""
        extra = [x.get("stimulus_text") or ""] + [str(r) for r in (x.get("roman_statements") or [])]
        return stem + re.sub(r"\s+", "", "|".join(extra)).lower()

    lbl_idx_map_dup = {"ক": 0, "খ": 1, "গ": 2, "ঘ": 3}

    def _qa_concept_kws(q_obj: dict) -> set[str]:
        opts_l = q_obj.get("options") or []
        c_i = lbl_idx_map_dup.get(q_obj.get("correct_option") or "ক", 0)
        ans_t = opts_l[c_i] if 0 <= c_i < len(opts_l) else ""
        return _extract_content_keywords(f"{q_obj.get('question_text', '')} {ans_t}")

    existing_q_norms = {_full_sig(x) for x in state["questions"] if _full_sig(x)}
    existing_qa_sets = [
        _qa_concept_kws(x)
        for x in state["questions"]
        if not x.get("roman_statements") and not x.get("stimulus_text")
    ]
    for offset, item in enumerate(q_raw):
        q_serial = start_idx + offset
        norm_q = _normalize_question_dict(item, q_serial)
        if _is_non_mcq_task_box_text(norm_q["question_text"]) or _is_non_mcq_task_box_text(norm_q["stimulus_text"]):
            continue
        opts_ok = all(bool(str(x).strip()) for x in norm_q["options"])
        qt_check = norm_q["question_text"]
        is_fake_q = ("নিচের উদ্দীপকটি" in qt_check and "উত্তর দাও" in qt_check)
        if not qt_check or is_fake_q or not opts_ok:
            incomplete_qs.append(to_bn_num(q_serial))
        # বাংলা মাধ্যমের বিষয়ে পুরো প্রশ্ন ইংরেজিতে এলে তা শনাক্ত করা
        if not is_english_subject and qt_check:
            has_bn = bool(re.search(r"[\u0980-\u09FF]", qt_check))
            en_letters = len(re.findall(r"[A-Za-z]", qt_check))
            if not has_bn and en_letters >= 18:
                english_only_qs.append(to_bn_num(q_serial))
        # হুবহু একই প্রশ্ন, উদ্দীপক নম্বর বদলে একই প্রশ্ন, বা কেবল সংখ্যা বদলে একই কাঠামোর পুনরাবৃত্তি এড়ানো
        q_sig = _full_sig(norm_q)
        if q_sig and q_sig in existing_q_norms:
            continue
        # একই সংজ্ঞার উল্টো প্রশ্ন (যেমন Q15 উপযোগের সংজ্ঞা বনাম Q16 অভাব পূরণের ক্ষমতাকে কী বলে) এড়ানো
        if not norm_q.get("roman_statements") and not norm_q.get("stimulus_text") and not re.search(r"[০-৯0-9]", qt_check):
            cur_qa_kws = _qa_concept_kws(norm_q)
            if len(cur_qa_kws) >= 3 and any(
                len(prev_kws) >= 3 and len(cur_qa_kws & prev_kws) >= max(3, int(0.8 * min(len(cur_qa_kws), len(prev_kws))))
                for prev_kws in existing_qa_sets
            ):
                continue
            if len(cur_qa_kws) >= 3:
                existing_qa_sets.append(cur_qa_kws)
        if q_sig:
            existing_q_norms.add(q_sig)
        normalized_batch.append(norm_q)

    if english_only_qs:
        e_list = ", ".join(english_only_qs[:6])
        return (
            f"ত্রুটি: প্রশ্ন নং ({e_list}) ইংরেজিতে লেখা হয়েছে, কিন্তু বিষয়টি বাংলা মাধ্যমের ({state['subject_name']})। "
            "সবগুলো প্রশ্ন ও অপশন অবশ্যই বিশুদ্ধ বাংলায় লিখে আবার `create_board_exam_paper` কল করো।"
        )

    # চীনা/রুশ/হিন্দি/আরবি অক্ষর বিভ্রাট (যেমন চার尔সের) শনাক্ত করে আটকে দেওয়া (\u0964 '।' বাংলা দাঁড়ি বাদে)
    foreign_script_qs = []
    _foreign_re = re.compile(r"[\u4e00-\u9fff\u0400-\u04ff\u0900-\u0963\u0966-\u097f\u0600-\u06ff]")
    for offset, norm_q in enumerate(normalized_batch):
        blob_f = " ".join([
            str(norm_q.get("stimulus_text") or ""),
            str(norm_q.get("question_text") or ""),
            " ".join(str(x) for x in (norm_q.get("options") or [])),
        ])
        if _foreign_re.search(blob_f):
            foreign_script_qs.append(to_bn_num(start_idx + offset))
    if foreign_script_qs:
        return (
            f"ত্রুটি: প্রশ্ন নং ({', '.join(foreign_script_qs[:6])})-এ বাংলা লেখার ভেতরে অ-বাংলা (চীনা/হিন্দি/রুশ) অক্ষর ঢুকে পড়েছে। "
            "সব শব্দ বিশুদ্ধ বাংলায় সংশোধন করে আবার `create_board_exam_paper` কল করো।"
        )

    # প্রথম ব্যাচেই অসম্পূর্ণ (যেমন ২৫ প্রশ্নের পরীক্ষায় মাত্র ১০টি প্রশ্ন) পাঠানো আটকানো
    if not append_mode and not st.session_state.get("_sr_direct"):
        try:
            _req_marks = int(str(full_marks or "").translate(_BN_DIGITS_MAP))
        except Exception:
            _req_marks = len(normalized_batch)
        _dur_m = re.search(r"([০-৯0-9]+)", str(duration or ""))
        _dur_num = int(_dur_m.group(1).translate(_BN_DIGITS_MAP)) if _dur_m else 0
        _expected_q = max(_req_marks, _dur_num if 15 <= _dur_num <= 50 else 0)
        state["expected_total"] = _expected_q
        _req_ctx_norm = unicodedata.normalize("NFC", st.session_state.get("_active_user_req", "")).translate(_BN_DIGITS_MAP)
        _allows_10_batch = bool(re.search(r"10\s*(?:টি|টা)?\s*(?:করে|প্রশ্ন)", _req_ctx_norm))
        _min_first_batch = 10 if _allows_10_batch else 15
        if _expected_q >= 15 and len(normalized_batch) < _min_first_batch:
            return (
                f"⛔ অসম্পূর্ণ ব্যাচ: পরীক্ষার লক্ষ্যমাত্রা {_expected_q}টি প্রশ্ন হলেও তুমি মাত্র {to_bn_num(len(normalized_batch))}টি প্রশ্ন পাঠিয়েছ! "
                f"একবারে কমপক্ষে {to_bn_num(_min_first_batch)}টি (অথবা {_expected_q}টি ≤ ৩০ হলে একবারেই পুরো {_expected_q}টি) প্রশ্ন—"
                "যার মধ্যে বহুপদী (i, ii, iii), অভিন্ন তথ্যভিত্তিক উদ্দীপক ও ভিন্ন ভিন্ন চিত্রযুক্ত প্রশ্ন থাকবে—দিয়ে `create_board_exam_paper` কল করো।"
            )

    if not normalized_batch:
        return (
            f"ত্রুটি: পাঠানো সবগুলো প্রশ্নই আগের প্রশ্নগুলোর পুনরাবৃত্তি হওয়ায় ০টি নতুন প্রশ্ন যুক্ত হয়েছে "
            f"(বর্তমানে মোট {to_bn_num(len(state['questions']))}টি প্রশ্ন আছে)। "
            "আগের প্রশ্নগুলোর বিষয়বস্তু বাদ দিয়ে সম্পূর্ণ ভিন্ন টপিক থেকে নতুন প্রশ্ন লিখে আবার `create_board_exam_paper` কল করো।"
        )

    # নির্ধারিত অধ্যায়-সীমা যাচাই (যেমন ৩য় ও ৯ম অধ্যায় চাইলে ৮ম অধ্যায়ের দর্পণের প্রশ্ন ও চিত্র আটকে দেওয়া)
    _req_str_ctx = unicodedata.normalize("NFC", st.session_state.get("_active_user_req", ""))
    _req_ch_nums = {
        int(m_c.group(1).translate(_BN_DIGITS_MAP))
        for m_c in re.finditer(r"([০-৯0-9]+)(?:ম|য়|য়|র্থ|ষ্ঠ|শ|তম)?\s*(?:ও\s*[০-৯0-9]+(?:ম|য়|য়|র্থ|ষ্ঠ|শ|তম)?\s*)?অধ্যায়", _req_str_ctx)
    }
    for m_c2 in re.finditer(r"(?:ও|,|এবং)\s*([০-৯0-9]+)(?:ম|য়|য়|র্থ|ষ্ঠ|শ|তম)?\s*অধ্যায়", _req_str_ctx):
        _req_ch_nums.add(int(m_c2.group(1).translate(_BN_DIGITS_MAP)))
    for m_en_c in re.finditer(r"\bchapter\s*([0-9]+)(?:\s*(?:and|&|,)\s*([0-9]+))?", _req_str_ctx, re.IGNORECASE):
        _req_ch_nums.add(int(m_en_c.group(1)))
        if m_en_c.group(2):
            _req_ch_nums.add(int(m_en_c.group(2)))

    if "পদার্থ" in (state["subject_name"] or "") and _req_ch_nums:
        if 9 in _req_ch_nums and 8 not in _req_ch_nums:
            # ৮ম অধ্যায়ের দর্পণের প্রিসেট চিত্র সরানো
            for nq_item in normalized_batch:
                if nq_item.get("diagram_type") in ("concave_mirror", "mirror_reflection", "spherical_mirror"):
                    nq_item["diagram_type"] = ""
            if not st.session_state.get("_sr_direct") and st.session_state.get("_ch_scope_retries", 0) < 1:
                off_ch_qs = []
                for offset, norm_q in enumerate(normalized_batch):
                    blob_ch = f"{norm_q.get('stimulus_text', '')} {norm_q.get('question_text', '')}"
                    if any(w in blob_ch for w in ("দর্পণ", "বক্রতার কেন্দ্র", "মেরু")) and not any(w in blob_ch for w in ("লেন্স", "প্রতিসরণ")):
                        off_ch_qs.append(to_bn_num(start_idx + offset))
                if off_ch_qs:
                    st.session_state["_ch_scope_retries"] = st.session_state.get("_ch_scope_retries", 0) + 1
                    log_tool(f"⛔ অধ্যায়-সীমা যাচাই: প্রশ্ন নং ({', '.join(off_ch_qs)}) ৮ম অধ্যায়ের (দর্পণ) হওয়ায় সংশোধন চাওয়া হয়েছে")
                    return (
                        f"⛔ অধ্যায়-বহির্ভূত প্রশ্ন: প্রশ্ন নং ({', '.join(off_ch_qs)}) ৮ম অধ্যায়ের (দর্পণ/আলোর প্রতিফলন) প্রশ্ন, "
                        "কিন্তু পরীক্ষায় কেবল ৯ম অধ্যায় (আলোর প্রতিসরণ, সংকট কোণ, পূর্ণ অভ্যন্তরীণ প্রতিফলন, প্রিজম ও লেন্স) চাওয়া হয়েছে। "
                        "দর্পণের প্রশ্নগুলো বাদ দিয়ে ৯ম অধ্যায় থেকে নতুন প্রশ্ন দিয়ে আবার `create_board_exam_paper` কল করো।"
                    )

    # একই প্রশ্নে দুই বা তার বেশি অপশন হুবহু এক হলে ব্যাচ ফেরত দেওয়া
    dup_opt_qs = []
    for offset, norm_q in enumerate(normalized_batch):
        _keys = [_opt_dup_norm_key(x) for x in norm_q["options"]]
        if len(set(_keys)) < len(_keys):
            dup_opt_qs.append(to_bn_num(start_idx + offset))
    if dup_opt_qs:
        return (
            f"ত্রুটি: প্রশ্ন নং ({', '.join(dup_opt_qs[:6])})-এ দুটি বা তার বেশি অপশন হুবহু একই। "
            "প্রতিটি প্রশ্নের চারটি অপশন আলাদা হতে হবে (যেমন 'i, ii ও iii' ও 'i, ii ও iii (সবগুলি)' একসঙ্গে দেওয়া যাবে না)। "
            "সংশোধন করে আবার `create_board_exam_paper` কল করো।"
        )

    missing_stim_qs = []
    missing_diag_qs = []
    for offset, norm_q in enumerate(normalized_batch):
        q_serial = start_idx + offset
        qt = norm_q["question_text"]
        stx = norm_q["stimulus_text"]
        has_diag_spec = bool(norm_q["stimulus_diagram_code"] or norm_q.get("diagram_type"))
        has_stim = bool(stx or norm_q["stimulus_table"] or has_diag_spec)
        if ("উদ্দীপক" in qt) and not has_stim and offset == 0:
            missing_stim_qs.append(to_bn_num(q_serial))
        if any(w in (qt + " " + stx) for w in ("তীরচিত্র", "ভেনচিত্র", "লেখচিত্র", "চিত্রে", "চিত্রটি")) and not has_diag_spec:
            missing_diag_qs.append(to_bn_num(q_serial))

    missing_roman_qs = []
    for offset, norm_q in enumerate(normalized_batch):
        q_serial = start_idx + offset
        opts_str = " ".join(str(x) for x in norm_q["options"])
        if ("i ও ii" in opts_str or "i, ii ও iii" in opts_str) and not norm_q["roman_statements"]:
            missing_roman_qs.append(to_bn_num(q_serial))

    if missing_roman_qs:
        r_list = ", ".join(missing_roman_qs[:6])
        return (
            f"ত্রুটি: বহুপদী প্রশ্ন নং ({r_list})-এ অপশন (i ও ii / i, ii ও iii) দেওয়া হলেও "
            "'roman_statements'-এ i, ii, iii তিনটি বিবৃতি দেওয়া হয়নি। "
            "প্রতিটি বহুপদী প্রশ্নে অবশ্যই 'roman_statements': ['i. ...', 'ii. ...', 'iii. ...'] দিয়ে আবার কল করো।"
        )

    # চিত্রের কথা উল্লেখ থাকলে কিন্তু কোড না দিলে পুরো ফাইল বাতিল না করে (যাতে ডাউনলোড বাটন না হারায়) কেবল নোট রাখা
    diag_warning_note = ""
    if missing_diag_qs:
        d_list = ", ".join(missing_diag_qs[:6])
        diag_warning_note = f" (নোট: প্রশ্ন নং {d_list}-এ চিত্রের কোড ছিল না)"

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

    # অধ্যায়-যাচাই হার্ড-ব্লক: PDF আপলোড করা থাকলে বই না পড়ে বা অন্য অধ্যায় থেকে প্রশ্ন এলে আটকে দেওয়া
    grounding_err = _verify_chapter_grounding(normalized_batch, state["subject_name"])
    if grounding_err:
        log_tool("⛔ অধ্যায়-যাচাই হার্ড-ব্লক সক্রিয়: ভুল অধ্যায়ের প্রশ্ন আটকে দেওয়া হয়েছে")
        return grounding_err

    # চিত্র ডুপ্লিকেট পরিষ্কার ও সংযোগ নিশ্চিতকরণ (কোনো অতিরিক্ত API কল ছাড়াই)
    _d_dedup, _d_linked = _deduplicate_and_link_diagrams(normalized_batch, state["questions"])
    if _d_dedup > 0:
        log_tool(f"🛠️ ডুপ্লিকেট প্রিসেট চিত্র অপসারণ: {to_bn_num(_d_dedup)}টি পুনরাবৃত্তি সরানো হয়েছে")

    # বোর্ড/পিডিএফ স্ট্যান্ডার্ড ব্লুপ্রিন্ট যাচাই (প্রতি টার্নে সর্বোচ্চ ১ বার রিট্রাই, যাতে API কোটা নষ্ট না হয়)
    if not st.session_state.get("_sr_direct") and st.session_state.get("_bp_retries", 0) < 1:
        combined_for_check = list(state["questions"]) + list(normalized_batch)
        try:
            _fm_int = int(str(state.get("full_marks") or len(combined_for_check)).translate(_BN_DIGITS_MAP))
        except Exception:
            _fm_int = len(combined_for_check)
        _exp_total = max(_fm_int, int(state.get("expected_total") or 0))
        blueprint_err = _validate_board_paper_blueprint(
            combined_for_check,
            target_total=max(len(combined_for_check), _exp_total),
            subject_name=state["subject_name"],
        )
        if blueprint_err:
            st.session_state["_bp_retries"] = st.session_state.get("_bp_retries", 0) + 1
            log_tool("⛔ বোর্ড ব্লুপ্রিন্ট যাচাই (১/১): বহুপদী/উদ্দীপক ঘাটতি থাকায় সংশোধন চাওয়া হয়েছে")
            return blueprint_err

    # স্বয়ংক্রিয় বুক-ইমেজ এক্সট্র্যাক্টর: পঠিত PDF পৃষ্ঠাগুলো থেকে বইয়ের আসল চিত্র স্বয়ংক্রিয়ভাবে যুক্ত করা
    auto_book_figs = _auto_attach_book_figures(
        normalized_batch, state["questions"], state["subject_name"], max_target=3
    )
    if auto_book_figs > 0:
        log_tool(f"🖼️ স্বয়ংক্রিয় বুক-ইমেজ এক্সট্র্যাক্টর: মূল বই থেকে {to_bn_num(auto_book_figs)}টি আসল চিত্র যুক্ত করা হয়েছে")

    # পোস্ট-অডিট ডুপ্লিকেট অপশন সংশোধন ও শাফলিং
    dedup_cnt = _deduplicate_question_options(normalized_batch)
    if dedup_cnt > 0:
        log_tool(f"🛠️ ডুপ্লিকেট অপশন অটো-ফিক্স: {to_bn_num(dedup_cnt)}টি অপশন স্বয়ংক্রিয়ভাবে স্বতন্ত্র করা হয়েছে")
    _shuffle_question_options(normalized_batch)

    state["questions"].extend(normalized_batch)

    # স্বয়ংক্রিয় উত্তরমালা যাচাই (Auto Answer-Key Auditor): প্রতিটি ব্যাচে আলাদা না চালিয়ে
    # কেবল চূড়ান্ত ব্যাচে সবগুলো প্রশ্নের উত্তর একবারে যাচাই করলে ১টি পূর্ণ LLM কল সাশ্রয় হয়
    try:
        _fm_goal = int(str(state.get("full_marks") or "").translate(_BN_DIGITS_MAP))
    except Exception:
        _fm_goal = 0
    _req_goal = _extract_requested_q_count(st.session_state.get("_active_user_req", "")) or 0
    _final_goal = max(_fm_goal, int(state.get("expected_total") or 0), _req_goal)
    _is_final_batch = (len(state["questions"]) >= _final_goal) or (_final_goal == 0 and not append_mode)

    if _is_final_batch and not state.get("_audited_done"):
        fixed_ans_cnt = _audit_and_fix_answer_key(state["questions"], state["subject_name"])
        state["_audited_done"] = True
        if fixed_ans_cnt > 0:
            _deduplicate_question_options(state["questions"])
            log_tool(f"✅ উত্তরমালা অডিটর: {to_bn_num(fixed_ans_cnt)}টি প্রশ্নের উত্তর স্বয়ংক্রিয়ভাবে যাচাই ও সংশোধন করা হয়েছে")
    # মোট প্রশ্ন সংখ্যার সাথে পূর্ণমানের সামঞ্জস্য রাখা
    state["full_marks"] = to_bn_num(len(state["questions"]))

    total_now, rendered_imgs = _render_board_docx_from_state(clean_name, state)

    # লো-ইমেজ গার্ড: ১৫–২০ প্রশ্নে কমপক্ষে ২টি এবং ২৫–৩০ প্রশ্নে কমপক্ষে ৩টি ভিন্ন চিত্র নিশ্চিত করা
    req_diags_now = _required_diagram_count(total_now, state["subject_name"])
    if rendered_imgs < req_diags_now and not st.session_state.get("_sr_direct"):
        if _find_pdf_doc() is not None:
            if rendered_imgs == 0:
                if not _has_pypdfium2():
                    log_tool("⚠️ বইয়ের চিত্র ক্রপ ব্যর্থ: আপনার GitHub রিপোজিটরির requirements.txt-এ `pypdfium2` ও `Pillow` যুক্ত নেই।")
                else:
                    log_tool("⚠️ পঠিত PDF পৃষ্ঠাগুলোতে কোনো স্পষ্ট চিত্র পাওয়া যায়নি বা ক্রপ করা যায়নি (বানানো প্রিসেট চিত্র বন্ধ রাখা হয়েছে)।")
        else:
            fallback_added = _auto_attach_relevant_presets(
                state["questions"], state["subject_name"], [], max_target=req_diags_now
            )
            if fallback_added > 0:
                log_tool(f"🛡️ চিত্র-বৈচিত্র্য গার্ড: আরও {to_bn_num(fallback_added)}টি ভিন্ন প্রাসঙ্গিক চিত্র যুক্ত করা হয়েছে")
                total_now, rendered_imgs = _render_board_docx_from_state(clean_name, state)

    diag_count = rendered_imgs

    st.session_state["latest_docx"] = clean_name
    if "current_docx" in st.session_state and clean_name not in st.session_state.current_docx:
        st.session_state.current_docx.append(clean_name)

    action_word = "যুক্ত হয়ে মোট" if append_mode else "তৈরি হয়েছে ("
    log_tool(
        f"📄 বোর্ড মডেল টেস্ট পেপার টুল: '{clean_name}' ({to_bn_num(total_now)}টি প্রশ্ন, {to_bn_num(num_cols)} কলাম)"
    )
    return (
        f"'{clean_name}' ফাইলে {to_bn_num(len(normalized_batch))}টি প্রশ্ন {action_word} "
        f"{to_bn_num(total_now)}টি প্রশ্ন সম্পন্ন হয়েছে ({to_bn_num(num_cols)} কলাম, "
        f"চিত্র: {to_bn_num(diag_count)}টি, OMR ও উত্তরমালাসহ)।{diag_warning_note}"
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
                    model=_get_fallback_models(client)[0],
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
    failed_labels: list[str] = []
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
        batch_ok = False

        for attempt in range(1, 3):
            try:
                res = client.models.generate_content(
                    model=_get_fallback_models(client)[0],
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
                    got = len(batch_records)
                    if got < len(batch):
                        failed_labels.extend(it["label"] for it in batch[got:])
                    batch_ok = got > 0
                if batch_ok:
                    break
                if attempt < 2:
                    time.sleep(2)
            except Exception:
                if attempt < 2:
                    time.sleep(2)

        if not batch_ok:
            failed_labels.extend(it["label"] for it in batch)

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

    if failed_labels:
        md_lines.append(
            f"\n⚠️ **{to_bn_num(len(failed_labels))}টি খাতা পড়া যায়নি (ফলাফলে নেই):** "
            + ", ".join(failed_labels[:20])
            + " — ছবির মান যাচাই করে শুধু এগুলো আবার আপলোড করে চালান।"
        )
    md_lines.append(f"\n📥 সম্পূর্ণ মেধাতালিকা ও ভুল প্রশ্নের বিবরণসহ **`{saved_xlsx}`** ফাইলটি নিচে ডাউনলোড করুন।")
    return "\n".join(md_lines)


def load_book_from_drive(drive_url: str, book_title: str = "") -> str:
    """Google Drive শেয়ার লিংক বা PDF URL থেকে সরাসরি বই লোড ও ইনডেক্স করে এবং লাইব্রেরিতে যুক্ত করে।"""
    pdf_bytes, status = _download_pdf_from_url(drive_url)
    if not pdf_bytes:
        return f"ড্রাইভ থেকে বই লোড ব্যর্থ হয়েছে: {status}"

    clean_title = (book_title or "").strip() or "Drive_Book.pdf"
    if not clean_title.lower().endswith(".pdf"):
        display_name = clean_title + ".pdf"
    else:
        display_name = clean_title

    doc_entry = process_pdf_bytes(pdf_bytes, display_name, st.session_state.client)
    existing = [
        d
        for d in st.session_state.get("uploaded_docs_list", [])
        if d.get("name") != display_name
    ]
    existing.append(doc_entry)
    st.session_state.uploaded_docs_list = existing

    # লাইব্রেরিতেও সেভ রাখা
    lib_key = clean_title.removesuffix(".pdf").strip() or display_name
    books = load_drive_books()
    books[lib_key] = drive_url.strip()
    try:
        save_drive_books(books)
    except Exception:
        pass

    ch_cnt = len(doc_entry.get("chapters") or [])
    log_tool(f"☁️ ড্রাইভ PDF লোডার: '{display_name}' ({doc_entry['mode']})")
    return (
        f"Google Drive থেকে '{display_name}' সফলভাবে লোড ও ইনডেক্স হয়েছে "
        f"({doc_entry['mode']}, মোট {ch_cnt}টি অধ্যায় শনাক্ত)। "
        "এখন read_pdf_chapter বা read_pdf_pages দিয়ে যেকোনো অধ্যায় পড়ে প্রশ্নপত্র তৈরি করতে পারো।"
    )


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


def _read_pdf_chapter_impl(chapter_query: str, filename: str = "") -> str:
    """প্রথম অধ্যায়, দ্বিতীয় অধ্যায়, ৩য় অধ্যায় বা অধ্যায়ের নাম অনুযায়ী পুরো অধ্যায় পড়ে আনে।"""
    pdf_doc = _find_pdf_doc(filename)
    if not pdf_doc:
        return (
            "বর্তমানে কোনো PDF বই আপলোড করা নেই। "
            "নিচের '+' বাটন থেকে বইয়ের PDF আপলোড করুন।"
        )

    query_clean = unicodedata.normalize("NFC", (chapter_query or "").strip())
    if re.fullmatch(r"(?:সকল|সব|সমস্ত)\s*(?:অধ্যায়|অধ্যায়|chapter|chapters)", query_clean, re.IGNORECASE):
        ch_list_all = pdf_doc.get("chapters") or []
        if ch_list_all:
            s_all = ch_list_all[0]["start_page"]
            e_all = min(pdf_doc.get("total_pages", s_all + 24), s_all + 24)
            log_tool(f"📘 সকল অধ্যায় রিডার: পৃষ্ঠা {s_all}–{e_all} (মোট {len(ch_list_all)}টি অধ্যায়)")
            txt_all = read_pdf_pages(start_page=s_all, end_page=e_all, filename=filename)
            st.session_state["last_read_chapter_label"] = "সকল অধ্যায়"
            return txt_all
        return list_pdf_chapters(filename=filename)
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
        # অধ্যায়-শিরোনাম যাচাই ও বহু-ধাপ অটো-অফসেট ক্যালিব্রেশন (স্ক্যানড PDF-এ প্রচ্ছদ/সূচিপত্র অফসেট স্বয়ংক্রিয়ভাবে মেলানো)
        mismatch_warn = ""
        title_words = [w for w in re.split(r"\s+", ch_title) if len(w) >= 3]
        content_norm = unicodedata.normalize("NFC", content or "").lower()
        total_p = pdf_doc.get("total_pages", e_page)
        if title_words and not any(w.lower() in content_norm for w in title_words):
            found_shifted = False
            for delta in (6, 12, -6, 18):
                cand_s = max(1, min(s_page + delta, total_p))
                cand_e = max(cand_s, min(e_page + delta, total_p))
                if cand_s == s_page:
                    continue
                probe_end = min(cand_s + 2, cand_e)
                probe_txt = read_pdf_pages(start_page=cand_s, end_page=probe_end, filename=filename)
                if any(w.lower() in unicodedata.normalize("NFC", probe_txt or "").lower() for w in title_words):
                    log_tool(f"🔄 অটো-অফসেট সংশোধন (+{delta}): '{ch_title}' পাওয়া গেছে পৃষ্ঠা {cand_s}–{cand_e}-এ")
                    content = read_pdf_pages(start_page=cand_s, end_page=cand_e, filename=filename)
                    s_page, e_page = cand_s, cand_e
                    found_shifted = True
                    break
            if not found_shifted:
                mismatch_warn = (
                    f"\n\n[⚠️ অধ্যায়-মিল সতর্কতা: পঠিত পৃষ্ঠা ({s_page}–{e_page})-এ '{ch_title}' শিরোনামটি স্পষ্ট পাওয়া যায়নি। "
                    f"প্রশ্ন বানানোর আগে read_pdf_pages দিয়ে '{ch_title}' অধ্যায়ের সঠিক পৃষ্ঠা নিশ্চিত হয়ে নেবে!]"
                )
        st.session_state["last_read_pages_range"] = (s_page, e_page)
        final_ch_out = f"=== নির্বাচিত অধ্যায়: {full_header} ===\n{content}{extra_note}{mismatch_warn}"
        st.session_state["last_read_chapter_label"] = full_header
        return final_ch_out

    return search_pdf_topic(keyword=query_clean, filename=filename)


def _chapter_context(limit: int) -> str:
    """পঠিত সব অধ্যায় থেকে সমান ভাগে টেক্সট নেয়।"""
    parts = list((st.session_state.get("_turn_chapters") or {}).values())
    if not parts or not st.session_state.get("last_read_chapter_text"):
        return (st.session_state.get("last_read_chapter_text") or "")[:limit]
    share = limit // len(parts)
    return "\n\n".join(t[:share] for t in parts)


def _remember_chapter(key, text: str):
    chapters = st.session_state.setdefault("_turn_chapters", {})
    chapters[key] = text
    st.session_state["last_read_chapter_text"] = "\n\n".join(chapters.values())


def read_pdf_chapter(chapter_query: str, filename: str = "") -> str:
    """প্রথম অধ্যায়, দ্বিতীয় অধ্যায়, ৩য় অধ্যায় বা অধ্যায়ের নাম অনুযায়ী পুরো অধ্যায় পড়ে আনে।"""
    st.session_state["_inside_chapter_read"] = True
    try:
        out = _read_pdf_chapter_impl(chapter_query, filename)
    finally:
        st.session_state["_inside_chapter_read"] = False
    if out.startswith("=== নির্বাচিত অধ্যায়") or out.startswith("ফাইল:"):
        _remember_chapter(out.split("\n", 1)[0] if out.startswith("===") else chapter_query, out[:22000])
    return out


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
    ocr_cached_pages = pdf_doc.setdefault("ocr_cached_pages", set())
    ocr_chunk_cache = pdf_doc.setdefault("ocr_chunk_cache", {})
    extracted_blocks = []
    scanned_indices = []
    emitted_cache_ids = set()

    for p_num in range(s_page, e_page + 1):
        p_txt = pages_list[p_num - 1] if (p_num - 1) < len(pages_list) else ""
        if _is_readable_unicode_text(p_txt):
            extracted_blocks.append(f"--- পৃষ্ঠা {p_num} ---\n{p_txt}")
        elif p_num in ocr_cached_pages and p_num in ocr_chunk_cache:
            cached_blk = ocr_chunk_cache[p_num]
            blk_id = id(cached_blk)
            if blk_id not in emitted_cache_ids:
                emitted_cache_ids.add(blk_id)
                extracted_blocks.append(cached_blk)
        else:
            scanned_indices.append(p_num)

    if scanned_indices and raw_bytes:
        try:
            reader = PdfReader(io.BytesIO(raw_bytes))
            # ৮ পৃষ্ঠা করে সমান্তরাল (Parallel) Vision OCR চালালে ২৫ পৃষ্ঠার অধ্যায় ৩টি সমান্তরাল কলেই দ্রুত পড়া হয়
            chunks = [scanned_indices[i : i + 8] for i in range(0, len(scanned_indices), 8)]
            chunk_payloads = []
            for chunk_pages in chunks:
                writer = PdfWriter()
                for p_num in chunk_pages:
                    writer.add_page(reader.pages[p_num - 1])
                buf = io.BytesIO()
                writer.write(buf)
                chunk_payloads.append((chunk_pages, buf.getvalue()))

            ocr_client = st.session_state.client
            models_snapshot = list(_get_fallback_models(ocr_client))

            def _ocr_chunk_worker(item_tuple):
                c_pages, pdf_slice = item_tuple
                p_labels = ", ".join(str(x) for x in c_pages)
                prompt_t = (
                    f"এই PDF অংশে মূল বইয়ের পৃষ্ঠা নম্বর ({p_labels}) রয়েছে। "
                    "প্রতিটি পৃষ্ঠার সব বাংলা লেখা, অধ্যায়ের শিরোনাম, সূত্র, সংখ্যা ও টেবিলের তথ্য "
                    "একটিও না বানিয়ে হুবহু টেক্সট আকারে বের করে দাও।"
                )
                part = types.Part.from_bytes(data=pdf_slice, mime_type="application/pdf")
                for m_name in models_snapshot:
                    for att in range(1, 3):
                        try:
                            res = ocr_client.models.generate_content(
                                model=m_name,
                                contents=[part, prompt_t],
                                config=types.GenerateContentConfig(temperature=0.1),
                            )
                            return c_pages, (res.text or "").strip()[:45000], ""
                        except errors.ServerError:
                            if att < 2:
                                time.sleep(1.5)
                        except errors.ClientError as ce:
                            es = str(ce)
                            if any(k in es for k in ("404", "NOT_FOUND", "429", "RESOURCE_EXHAUSTED", "400", "INVALID_ARGUMENT")):
                                break
                            return c_pages, "", es
                return c_pages, "", "OCR ব্যর্থ হয়েছে"

            if len(chunk_payloads) == 1:
                worker_results = [_ocr_chunk_worker(chunk_payloads[0])]
            else:
                with concurrent.futures.ThreadPoolExecutor(max_workers=min(3, len(chunk_payloads))) as pool:
                    worker_results = list(pool.map(_ocr_chunk_worker, chunk_payloads))

            for chunk_pages, ocr_out, err_msg in worker_results:
                page_labels = ", ".join(str(x) for x in chunk_pages)
                if ocr_out:
                    blk_str = f"--- স্ক্যানড পৃষ্ঠা ({page_labels}) OCR ---\n{ocr_out}"
                    extracted_blocks.append(blk_str)
                    # ব্যাচের সবগুলো পৃষ্ঠায় ক্যাশ সংরক্ষণ যাতে পরবর্তীতে আর OCR না লাগে
                    for cp in chunk_pages:
                        ocr_cached_pages.add(cp)
                        ocr_chunk_cache[cp] = blk_str
                elif err_msg:
                    extracted_blocks.append(f"[পৃষ্ঠা {page_labels} OCR ত্রুটি: {err_msg}]")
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
    full_result = (header + "\n\n".join(extracted_blocks))[:22000]
    if not st.session_state.get("_inside_chapter_read"):
        _remember_chapter((s_page, e_page), full_result)
    st.session_state["last_read_pages_range"] = (s_page, e_page)
    return full_result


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


def _send_draft_email(draft: dict) -> tuple[bool, str]:
    """ব্যবহারকারীর বাটন চাপার পরই কেবল এটি চলে।"""
    gmail_user = get_secret("GMAIL_USER")
    gmail_pass = get_secret("GMAIL_APP_PASSWORD").replace(" ", "")
    if not gmail_user or not gmail_pass:
        return False, "Secrets-এ `GMAIL_USER` এবং `GMAIL_APP_PASSWORD` সেট করা নেই।"
    try:
        msg = EmailMessage()
        msg["Subject"] = draft.get("subject", "")
        msg["From"] = gmail_user
        msg["To"] = draft.get("to", "")
        msg.set_content(draft.get("body", ""))
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=15) as smtp:
            smtp.login(gmail_user, gmail_pass)
            smtp.send_message(msg)
        return True, ""
    except Exception as e:
        return False, f"ইমেল পাঠাতে ত্রুটি হয়েছে: {str(e)}"


def draft_and_send_email(
    recipient_email: str,
    subject: str,
    body: str,
    confirm_send: bool = False,
) -> str:
    """ইমেলের খসড়া তৈরি করে স্ক্রিনে দেখায়। ইমেল নিজে পাঠানো যায় না; ব্যবহারকারী
    খসড়ার নিচের '📤 পাঠান' বাটনে চাপলে তবেই যায় (confirm_send উপেক্ষিত হয়)।
    """
    draft_info = {
        "to": recipient_email.strip(),
        "subject": subject.strip(),
        "body": body.strip(),
        "sent": False,
    }
    log_tool(f"✉️ ইমেল খসড়া টুল: '{recipient_email}'-এর জন্য ইমেল সাজানো হয়েছে")
    if "current_emails" in st.session_state:
        st.session_state.current_emails.append(draft_info)
    return (
        "ইমেলের খসড়া স্ক্রিনে দেখানো হয়েছে, কিন্তু ইমেল এখনো পাঠানো হয়নি। "
        "ব্যবহারকারীকে বলো খসড়ার নিচের '📤 পাঠান' বাটনে চাপলেই ইমেল যাবে। "
        "ইমেল পাঠানো হয়েছে বলে দাবি করবে না।"
    )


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
    try:
        _run_plot_code(matplotlib_code, {"fig": fig, "ax": ax})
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
                model=_get_fallback_models(client)[0],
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
# --- StudyRoom প্রশ্নব্যাংক (Agent API) টুল ---

_SR_DEFAULT_BASE = "https://srlms-api.studyroom.com.bd/api/v1/agent"


def _sr_call(method: str, path: str, params: dict | None = None, body: dict | None = None) -> tuple[dict | None, str]:
    """StudyRoom Agent API-তে অনুরোধ পাঠায়। (json, ত্রুটি-বার্তা) ফেরত দেয়।"""
    token = get_secret("STUDYROOM_AGENT_TOKEN")
    if not token:
        return None, "Secrets-এ `STUDYROOM_AGENT_TOKEN` সেট করা নেই।"
    base = (get_secret("STUDYROOM_API_BASE") or _SR_DEFAULT_BASE).rstrip("/")
    url = f"{base}/{path.lstrip('/')}"
    if params:
        clean = {k: v for k, v in params.items() if v not in (None, "", 0)}
        if clean:
            url += "?" + urllib.parse.urlencode(clean)
    data = json.dumps(body, ensure_ascii=False).encode("utf-8") if body is not None else None
    headers = {
        "X-Agent-Token": token,
        "Accept": "application/json",
        # Cloudflare ডিফল্ট "Python-urllib" User-Agent ব্লক করে (error 1010), তাই নিজস্ব পরিচয় দেওয়া হলো
        "User-Agent": "StudyRoomAgent/1.0 (+https://studyroom-agent.streamlit.app)",
    }
    if data is not None:
        headers["Content-Type"] = "application/json; charset=utf-8"
    req = urllib.request.Request(url, data=data, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=30) as resp:
            return json.loads(resp.read().decode("utf-8")), ""
    except urllib.error.HTTPError as e:
        try:
            detail = e.read().decode("utf-8")
        except Exception:
            detail = ""
        if e.code == 403 and "1010" in detail:
            return None, (
                "StudyRoom API ত্রুটি (403, Cloudflare 1010): সার্ভার এই অনুরোধের ব্রাউজার-স্বাক্ষর ব্লক করেছে। "
                "StudyRoom ডেভেলপারকে বলুন Streamlit Cloud-এর অনুরোধ (বা User-Agent 'StudyRoomAgent/1.0') "
                "Cloudflare-এ অনুমতি (allow/skip rule) দিতে।"
            )
        return None, f"StudyRoom API ত্রুটি ({e.code}): {detail}"
    except Exception as e:
        return None, f"StudyRoom API-তে সংযোগ ত্রুটি: {str(e)}"


def _sr_plain(txt) -> str:
    """HTML ট্যাগ সরিয়ে পাঠযোগ্য টেক্সট বানায় (LaTeX অক্ষত থাকে)।"""
    s = str(txt or "")
    s = re.sub(r"<img[^>]*>", " [ছবি] ", s, flags=re.IGNORECASE)
    s = re.sub(r"<br\s*/?>|</p>", "\n", s, flags=re.IGNORECASE)
    s = re.sub(r"<[^>]+>", "", s)
    return re.sub(r"[ \t]+", " ", s).strip()


def fetch_studyroom_data(
    resource: str = "questions",
    bank_name: str = "",
    topic_name: str = "",
    topic_id: int = 0,
    keyword: str = "",
    limit: int = 20,
    page: int = 1,
) -> str:
    """StudyRoom প্রশ্নব্যাংক থেকে তথ্য পড়ে। resource='banks' হলে ব্যাংকের তালিকা,
    'topics' হলে টপিক/অধ্যায়ের তালিকা (id, path, can_upload), 'questions' হলে সংরক্ষিত
    বহুনির্বাচনি প্রশ্ন। topic_name বা topic_id দিয়ে নির্দিষ্ট অধ্যায়ে সীমাবদ্ধ করা যায়।
    """
    res = (resource or "questions").strip().lower()
    if res not in ("banks", "topics", "questions"):
        return "resource অবশ্যই banks, topics বা questions হতে হবে।"
    params = {
        "resource": res,
        "bank_name": (bank_name or "").strip(),
        "topic_name": (topic_name or "").strip(),
        "topic_id": int(topic_id or 0),
        "keyword": (keyword or "").strip(),
        "limit": max(1, min(int(limit or 20), 50)),
        "page": max(1, int(page or 1)),
    }
    data, err = _sr_call("GET", "fetch", params=params)
    if err:
        return err
    if not isinstance(data, dict) or data.get("status") != "success":
        return f"StudyRoom API অপ্রত্যাশিত উত্তর দিয়েছে: {json.dumps(data, ensure_ascii=False)[:800]}"

    items = data.get("data") or []
    st.session_state["_sr_api_used"] = True
    if res == "questions" and items:
        st.session_state["_sr_fetched_questions"] = True
    log_tool(f"🏦 StudyRoom প্রশ্নব্যাংক: {res} পড়া হয়েছে ({len(items)}টি ফলাফল)")
    if not items:
        return f"কোনো ফলাফল পাওয়া যায়নি (resource={res})। নাম বা topic_id যাচাই করে আবার চেষ্টা করো।"

    lines = []
    if res == "banks":
        for b in items:
            lines.append(f"• id={b.get('id')} | {b.get('title')} | slug={b.get('slug')}")
    elif res == "topics":
        for t in items:
            up = "আপলোড করা যায়" if t.get("can_upload") else "শুধু পড়া"
            lines.append(f"• topic_id={t.get('id')} | bank_id={t.get('bank_id')} | {t.get('path') or t.get('title')} | {up}")
    else:
        for q in items:
            block = [f"[প্রশ্ন id={q.get('id')} | topic_id={q.get('topic_id')} | {q.get('difficulty', '-')}]"]
            if q.get("stimulus"):
                block.append(f"উদ্দীপক: {_sr_plain(q.get('stimulus'))}")
            block.append(_sr_plain(q.get("question_text")))
            for k, lbl in (("a", "ক"), ("b", "খ"), ("c", "গ"), ("d", "ঘ")):
                block.append(f"  ({lbl}) {_sr_plain(q.get('option_' + k))}")
            block.append(f"  সঠিক উত্তর: {q.get('correct_option')}")
            if q.get("explanation"):
                block.append(f"  ব্যাখ্যা: {_sr_plain(q.get('explanation'))}")
            lines.append("\n".join(block))
    extra = ""
    meta = data.get("meta") or data.get("pagination")
    if meta:
        extra = f"\n\n[পৃষ্ঠা তথ্য: {json.dumps(meta, ensure_ascii=False)}]"
    return "\n\n".join(lines)[:30000] + extra


def upload_to_studyroom(
    bank_name: str,
    questions_json: str,
    topic_name: str = "",
    topic_id: int = 0,
    create_test_paper: bool = False,
    test_title: str = "",
    duration_minutes: int = 30,
    negative_mark_per_wrong: float = 0.0,
) -> str:
    """তৈরি করা বহুনির্বাচনি প্রশ্ন StudyRoom প্রশ্নব্যাংকে আপলোড করে (অ্যাডমিন অনুমোদনের পর লাইভ হয়)।
    topic_name দিতে হবে 'বিষয় — অধ্যায়' পথসহ (যেমন 'অর্থনীতি ১ম পত্র — ২য় অধ্যায়'), অথবা
    fetch_studyroom_data(resource='topics') থেকে পাওয়া can_upload=true টপিকের topic_id।
    টপিক কখনো আন্দাজ করবে না। একবারে সর্বোচ্চ ২০০টি প্রশ্ন।
    """
    bank = (bank_name or "").strip()
    _scope = st.session_state.get("sr_scope")
    if _scope:
        if not _scope.get("topic_id"):
            return ("ত্রুটি: সক্রিয় সীমায় নির্দিষ্ট আপলোডযোগ্য টপিক নেই (শুধু বিষয়/অধ্যায় বাছা আছে)। "
                    "ব্যবহারকারীকে সাইডবারে আরও নিচের স্তরের টপিক বাছতে বলো। কিছু আপলোড হয়নি।")
        if int(topic_id or 0) != int(_scope["topic_id"]) or (bank and bank.lower() != str(_scope.get("bank", "")).lower()):
            return (f"ত্রুটি: সক্রিয় সীমা '{_scope.get('path')}' (ব্যাংক {_scope.get('bank')}, topic_id={_scope['topic_id']})। "
                    f"শুধু এই topic_id ও ব্যাংকে আপলোড করা যাবে; অন্য টপিকে নয়। কিছু আপলোড হয়নি।")
    if not bank:
        return "bank_name দিতে হবে (যেমন Academic)। আগে fetch_studyroom_data(resource='banks') চালাও।"
    if not (topic_name or "").strip() and not int(topic_id or 0):
        return "topic_name (বিষয় — অধ্যায়) অথবা topic_id দিতে হবে। আগে resource='topics' দিয়ে সঠিক টপিক খুঁজে নাও।"

    try:
        raw = json.loads(questions_json)
        if isinstance(raw, dict) and "questions" in raw:
            raw = raw["questions"]
        if not isinstance(raw, list) or not raw:
            return "questions_json অবশ্যই প্রশ্নের একটি অ-শূন্য JSON তালিকা হতে হবে।"
    except Exception as e:
        return f"questions_json সঠিক JSON নয়: {str(e)}"
    if len(raw) > 200:
        return "একবারে সর্বোচ্চ ২০০টি প্রশ্ন আপলোড করা যায়। ব্যাচে ভাগ করে আবার চালাও।"

    bn_to_en = {"ক": "A", "খ": "B", "গ": "C", "ঘ": "D"}
    payload_qs, problems, figure_qs = [], [], []
    for i, item in enumerate(raw, start=1):
        nq = _normalize_question_dict(item, i)
        q_text = _sr_plain(nq.get("question_text"))
        if nq.get("stimulus_text"):
            q_text = f"{_sr_plain(nq['stimulus_text'])}\n{q_text}".strip()
        tbl = nq.get("stimulus_table")
        if isinstance(tbl, list) and tbl and isinstance(tbl[0], list):
            tbl_txt = "\n".join(" | ".join(str(c) for c in row) for row in tbl)
            q_text = f"{tbl_txt}\n{q_text}".strip()
        if nq.get("roman_statements"):
            q_text += "\n" + "\n".join(str(r) for r in nq["roman_statements"])
            if nq.get("roman_prompt"):
                q_text += "\n" + str(nq["roman_prompt"])
        if nq.get("book_figure") or nq.get("stimulus_diagram_code") or nq.get("diagram_type"):
            figure_qs.append(str(i))
        opts = [_sr_plain(o) for o in (nq.get("options") or [])]
        corr = bn_to_en.get(nq.get("correct_option"), "")
        if isinstance(item, dict):
            ec = str(item.get("correct_option") or item.get("answer") or "").strip().strip("().").upper()
            if ec in ("A", "B", "C", "D"):
                corr = ec
        if not q_text or len(opts) < 4 or not all(opts[:4]):
            problems.append(f"প্রশ্ন {i}: প্রশ্ন বা চারটি অপশনের কোনোটি ফাঁকা")
            continue
        if any(len(o) > 255 for o in opts[:4]):
            problems.append(f"প্রশ্ন {i}: কোনো অপশন ২৫৫ অক্ষরের বেশি")
            continue
        if corr not in ("A", "B", "C", "D"):
            problems.append(f"প্রশ্ন {i}: সঠিক উত্তর (correct_option) অস্পষ্ট")
            continue
        diff = str((item or {}).get("difficulty", "")).strip().lower() if isinstance(item, dict) else ""
        entry = {
            "question_text": q_text,
            "option_a": opts[0], "option_b": opts[1], "option_c": opts[2], "option_d": opts[3],
            "correct_option": corr,
        }
        if nq.get("explanation"):
            entry["explanation"] = _sr_plain(nq["explanation"])
        if diff in ("easy", "medium", "hard"):
            entry["difficulty"] = diff
        payload_qs.append(entry)

    if problems:
        return ("ত্রুটি: কিছুই আপলোড হয়নি (সব-অথবা-কিছুই নয় নিয়ম)। সমস্যা: " + "; ".join(problems[:8])
                + "। ঠিক করে পুরো তালিকা আবার পাঠাও।")

    body = {"bank_name": bank, "questions": payload_qs}
    if int(topic_id or 0):
        body["topic_id"] = int(topic_id)
    else:
        body["topic_name"] = topic_name.strip()
    if create_test_paper:
        body["create_test_paper"] = True
        body["test_title"] = (test_title or "").strip() or "মডেল টেস্ট"
        body["duration_minutes"] = int(duration_minutes or 30)
        body["negative_mark_per_wrong"] = float(negative_mark_per_wrong or 0.0)

    data, err = _sr_call("POST", "upload", body=body)
    if err:
        return err
    if not isinstance(data, dict) or data.get("status") != "success":
        return f"আপলোড সফল হয়নি: {json.dumps(data, ensure_ascii=False)[:800]}"

    log_tool(f"⬆️ StudyRoom আপলোড: {data.get('topic', topic_name)} ({data.get('inserted_count')}টি প্রশ্ন)")
    msg = (
        f"আপলোড গৃহীত হয়েছে। টপিক: {data.get('topic')} | যুক্ত: {data.get('inserted_count')}টি | "
        f"ডুপ্লিকেট বাদ: {data.get('skipped_duplicates', 0)}টি | অবস্থা: {data.get('review_status')} "
        f"(অ্যাডমিন অনুমোদনের আগে প্রশ্ন ও টেস্ট লিংক খুলবে না)।"
    )
    if data.get("test_url"):
        msg += f" টেস্ট লিংক (অনুমোদনের পর): {data['test_url']}"
    if figure_qs:
        msg += (f" সতর্কতা: প্রশ্ন নং {', '.join(figure_qs[:15])}-এ চিত্র ছিল; API ছবি নেয় না, তাই চিত্র ছাড়া শুধু লেখা আপলোড হয়েছে।"
                " ব্যবহারকারীকে এটি জানাও।")
    return msg


agent_instruction = """
তুমি একজন বুদ্ধিমান ব্যক্তিগত সহকারী এজেন্ট (StudyRoom Agent)।
গুরুত্বপূর্ণ নিয়ম:
- ব্যবহারকারী যা বলবেন বা লিখবেন, সরাসরি সে অনুযায়ী কাজ করবে ও উত্তর দেবে। ব্যবহারকারী কী বলেছেন তা পুনরাবৃত্তি করবে না।
- বাংলা মাধ্যমের যেকোনো বিষয়ে (যেমন পদার্থবিজ্ঞান, রসায়ন, জীববিজ্ঞান, গণিত, অর্থনীতি) **সব প্রশ্ন ও অপশন অবশ্যই ১০০% বাংলায়** লিখবে—কখনোই কোনো ব্যাচ ইংরেজিতে লিখবে না। গাণিতিক মানের সাথে অবশ্যই সঠিক একক (যেমন N, kg, m/s, m/s², Pa, J) উল্লেখ করবে।
- **কঠোর Closed-Book (শুধু পঠিত পাঠ্যবই) নিয়ম:** পঠিত অধ্যায়ের টেক্সটে নেই এমন কোনো পরিভাষা, মডেল বা তথ্য (যেমন বইয়ে না থাকলে 'ফ্লুইড মোজাইক মডেল', 'পেপটিডোগ্লাইকান', 'আত্মঘাতী থলিকা', 'ক্রোমাটিন তন্তু'-র বদলে বইয়ের হুবহু 'ক্রোমাটিন জালিকা') বৈজ্ঞানিকভাবে সত্য হলেও প্রশ্ন বা অপশনে (distractor-এও) কখনোই ব্যবহার করবে না। সব প্রশ্ন ও পরিভাষা হুবহু পঠিত অধ্যায়ের ভেতর থেকেই হতে হবে।
- কোনো Word (.docx) বা Excel (.xlsx) প্রশ্নপত্র বা ফাইল তৈরি হয়েছে বলে কখনোই মিথ্যা দাবি করবে না: প্রকৃতপক্ষে 'create_board_exam_paper' বা 'export_to_excel' টুল কল করে সফল হলে তবেই ফাইল তৈরির কথা বলবে, এবং ডাউনলোড বাটন দেখানোর কোনো সীমাবদ্ধতা নেই।
- মডেল প্রশ্নপত্র বা টেস্ট পেপার Word (.docx) ফাইলে তৈরির নিয়ম (অত্যন্ত গুরুত্বপূর্ণ):
  ১) Word ফাইলে কখনোই <html>, <div>, <table>, <style> বা কোনো HTML ট্যাগ লিখবে না।
  ২) মডেল প্রশ্ন বা টেস্ট পেপার তৈরির জন্য অবশ্যই 'create_board_exam_paper' টুল ব্যবহার করবে।
  ৩) প্রতিটি প্রশ্নের JSON অবজেক্টে অবশ্যই নিচের ফরম্যাট হুবহু মানবে:
     - "q_no": "১"
     - "question_text": "প্রশ্নের সম্পূর্ণ মূল বাক্যটি এখানে লিখবে (কখনোই ফাঁকা রাখবে না)"
     - "options": {"ক": "প্রথম অপশনের লেখা", "খ": "দ্বিতীয় অপশনের লেখা", "গ": "তৃতীয় অপশনের লেখা", "ঘ": "চতুর্থ অপশনের লেখা"}
     - "correct_option": "ক" (বা খ/গ/ঘ)
     - "source_quote": "পঠিত অধ্যায়ের ঠিক কোন বাক্য বা তথ্য থেকে প্রশ্নটি করা হয়েছে (সংক্ষেপে; এটি শুধু যাচাইয়ের জন্য, Word ফাইলে ছাপা হবে না)"
     (নোট: options-এর ভেতরে কখনোই {'code': 'ক', 'text': '...'} জাতীয় নেস্টেড ডিকশনারি লিখবে না—সরাসরি সাধারণ স্ট্রিং লিখবে।)
  ৪) **বোর্ড ও পিডিএফ স্ট্যান্ডার্ড প্রশ্নপত্র ব্লুপ্রিন্ট (৩০ প্রশ্নের জন্য বাধ্যতামূলক):**
     - **দক্ষতার সুষম বণ্টন:** সব প্রশ্ন শুধু জ্ঞানমূলক বা একই তথ্যের পুনরাবৃত্তি হবে না। অবশ্যই জ্ঞানমূলক ~৪০% (১২টি), অনুধাবনমূলক ~৩০% (৯টি), প্রয়োগমূলক ~২০% (৬টি) এবং উচ্চতর দক্ষতা ~১০% (৩টি) বজায় রাখবে।
     - **বহুপদী সমাপ্তিসূচক প্রশ্ন (i, ii, iii):** ৩০ বা ২৫ প্রশ্নের সেটে **ঠিক ৪ থেকে ৫টি** বহুপদী প্রশ্ন রাখবে (যেমন ১, ১৩, ২০, ২৫, ২৮ নং)। প্রতিটি বহুপদী প্রশ্নে অবশ্যই `"roman_statements": ["i. ...", "ii. ...", "iii. ..."]` এবং `"options": {"ক": "i ও ii", "খ": "ii ও iii", "গ": "i ও iii", "ঘ": "i, ii ও iii"}` দেবে। বিবৃতিগুলো কখনোই `question_text`-এ `\n` দিয়ে লিখবে না।
  ৪ক) প্রশ্নের সংখ্যা ১০, ২০, ২৫, ৩০, ৫০ বা ১০০+ যাই হোক না কেন:
     - প্রশ্ন সংখ্যা ২৫ বা তার কম হলে একবারেই create_board_exam_paper(..., append_mode=False) চালাবে।
     - প্রশ্ন সংখ্যা ২৫-এর বেশি (যেমন ৩০, ৫০, ১০০টি) হলে সার্ভার টাইমআউট (503) ও আউটপুট কেটে যাওয়া রোধ করতে প্রতি ব্যাচে **২০–২৫টি করে প্রশ্ন** তৈরি করবে (যেমন ৩০টি হলে প্রথম ব্যাচে ২০টি ও দ্বিতীয় ব্যাচে ১০টি): প্রথম ব্যাচে append_mode=False এবং পরবর্তী প্রতিটি ব্যাচে একই filename দিয়ে append_mode=True চালাবে যতক্ষণ না কাঙ্ক্ষিত সবগুলো প্রশ্ন সম্পূর্ণ হয়!
  ৫) **অভিন্ন তথ্যভিত্তিক উদ্দীপক ও সংযুক্ত চিত্রের নিয়ম:**
     - ৩০ প্রশ্নের সেটে **৪ থেকে ৫টি আলাদা উদ্দীপক** থাকবে, যেগুলো থেকে মোট ৮–১০টি প্রশ্ন হবে (যেমন: "উদ্দীপকটি পড়ে ১ ও ২ নং প্রশ্নের উত্তর দাও:", "উদ্দীপকটি পড়ে ৯ ও ১০ নং প্রশ্নের উত্তর দাও:")। উদ্দীপকের প্রথম প্রশ্নে `'stimulus_title'` এবং `'stimulus_text'` / `'stimulus_table'` / `'diagram_type'` দেবে এবং ২য় প্রশ্নে একই উদ্দীপকের ওপর প্রয়োগ/উচ্চতর দক্ষতার প্রশ্ন করবে।
     - অর্থনীতি/বিজ্ঞান/গণিত বিষয়ে কমপক্ষে ১টি চিত্রভিত্তিক উদ্দীপক (যেমন ২৭ ও ২৮ নং প্রশ্নের জন্য `"stimulus_title": "চিত্রটি লক্ষ্য করে ২৭ ও ২৮ নং প্রশ্নের উত্তর দাও:"` এবং `"diagram_type": "demand_supply"`) রাখবে, যেখানে দুটি প্রশ্নই সরাসরি চিত্রের বিন্দু/রেখা (যেমন DD', SS', E বিন্দু) নিয়ে হবে। চিত্রের সাথে সম্পর্কহীন কোনো প্রশ্নের আগে কখনোই চিত্র বসাবে না।
  ৬) চিত্রযুক্ত প্রশ্নের নিয়ম (**আসল পাঠ্যবইয়ের চিত্রকে সর্বোচ্চ অগ্রাধিকার**):
     - আপলোড করা PDF বইয়ের পঠিত পৃষ্ঠাগুলোতে চিত্র/ডায়াগ্রাম থাকলে কখনোই বানানো বা একই ধরনের প্রিসেট চিত্র দেবে না—বরং **অবশ্যই কমপক্ষে ২–৪টি প্রশ্নে বইয়ের আসল চিত্র** ব্যবহার করতে `"book_figure": {"page": <PDF_পৃষ্ঠা_নম্বর>, "description": "<চিত্রের নাম বা নম্বর, যেমন চিত্র ৫.২: মানব পরিপাকতন্ত্র>"}` ফিল্ডটি দেবে! সিস্টেম নিজেই বইয়ের ওই পৃষ্ঠা থেকে আসল চিত্রটি ক্রপ করে প্রশ্নপত্রে বসিয়ে দেবে।
     - এবং যে প্রশ্নে চিত্র দেওয়া হবে, সেই প্রশ্নটি অবশ্যই ওই চিত্রের তথ্য/অংশবিশেষ নিয়েই করতে হবে (চিত্রের সাথে সম্পর্কহীন কোনো সাধারণ প্রশ্নে চিত্র বসাবে না)।
     - কেবল বইয়ে কোনো চিত্র না থাকলে বা বই ছাড়া সাধারণ প্রশ্নব্যাংক থেকে প্রশ্ন বানালে তখনই প্রিসেট `"diagram_type"` ব্যবহার করবে:
       * রসায়ন: `"heating_curve"` (তাপ প্রদানের বক্ররেখা), `"cooling_curve"` (শীতলীকরণ বক্ররেখা), `"particle_states"` (কঠিন-তরল-গ্যাসীয় কণার বিন্যাস), `"bohr_atom"` (পরমাণু শক্তিস্তর), `"activation_energy"` (বিক্রিয়া শক্তি লেখচিত্র)
       * **চিত্র সংখ্যার কঠোর নিয়ম:** বিজ্ঞান/গণিত/অর্থনীতি/পরিসংখ্যান বিষয়ে **১৫–২০টি প্রশ্নে ঠিক ২টি ভিন্ন চিত্রযুক্ত প্রশ্ন** এবং **২৫–৩০টি প্রশ্নে ঠিক ৩টি ভিন্ন চিত্রযুক্ত প্রশ্ন** অবশ্যই রাখবে। কখনোই একই প্রিসেট চিত্র একই প্রশ্নপত্রে দুবার বসাবে না; বৈচিত্র্যের জন্য ভিন্ন `diagram_type` অথবা সরাসরি কাস্টম `stimulus_diagram_code` ব্যবহার করবে।
       * পদার্থবিজ্ঞান (১৩টি অধ্যায়ের বহুবিধ প্রিসেট): ১ম অধ্যায় `"vernier_scale"` (ভার্নিয়ার স্কেল/পরিমাপ), ২য় অধ্যায় `"vt_graph"` / `"st_graph"` (কেবল গতি অধ্যায়), ৩য় অধ্যায় `"inclined_plane"` (কেবল আনত/ঢালু তলের প্রশ্নে), ৪র্থ অধ্যায় `"pendulum"` (সরল দোলক/কাজ-শক্তি), ৫ম অধ্যায় `"hydraulic_press"` (প্যাসকেলের সূত্র) / `"archimedes_buoyancy"` (আর্কিমিডিস ও প্লবতা) / `"liquid_pressure_depth"` (তরলের গভীরতা ও চাপ $P=h\rho g$) / `"barometer_torricelli"` (টোরিসেলির ব্যারোমিটার ও বায়ুমণ্ডলীয় চাপ), ৬ষ্ঠ অধ্যায় `"temp_scale"` (তাপমাত্রা স্কেল), ৭ম অধ্যায় `"wave"` (অনুপ্রস্থ তরঙ্গ ও $A, \lambda$) / `"echo_reflection"` (প্রতিধ্বনি ও প্রতিফলন) / `"longitudinal_wave"` (অনুদৈর্ঘ্য শব্দ তরঙ্গ: সংকোচন ও প্রসারণ), ৮ম অধ্যায় `"concave_mirror"` (দর্পণ/আলোর প্রতিফলন), ৯ম অধ্যায় `"prism_refraction"` / `"convex_lens"` (আলোর প্রতিসরণ/লেন্স), ১০ম অধ্যায় `"electric_field"` (আধান/স্থির বিদ্যুৎ), ১১শ অধ্যায় `"circuit_series"` / `"circuit_parallel"` (চল বিদ্যুৎ/বর্তনী), ১২শ অধ্যায় `"transformer"` (ট্রান্সফরমার/চৌম্বক ক্রিয়া), ১৩শ অধ্যায় `"pn_diode"` (p-n ডায়োড/তেজস্ক্রিয়তা)
       * গণিত: `"venn"`, `"arrow_mapping"`, `"func_graph"`, `"right_triangle"`, `"equilateral_triangle"`, `"circle"`, `"sector"`, `"rectangle"`, `"cylinder"`, `"cone"`, `"rhombus"`
       * পরিসংখ্যান: `"histogram"`, `"ogive"`
       * অর্থনীতি: `"demand_supply"`, `"demand_curve"`, `"supply_curve"`, `"ppc"`, `"tu_mu"`
       * জীববিজ্ঞান (১৪টি অধ্যায়ের প্রিসেট): ১ম অধ্যায় `"five_kingdom"`, ২য় অধ্যায় `"mitochondria"` / `"chloroplast"` / `"nucleus"` / `"plant_cell"` / `"animal_cell"`, ৩য় অধ্যায় `"mitosis_metaphase"` / `"mitosis_anaphase"` / `"cell_cycle"`, ৪র্থ অধ্যায় `"atp_cycle"`, ৫ম অধ্যায় `"digestive_system"`, ৬ষ্ঠ অধ্যায় `"human_heart"` / `"stomata"`, ৭ম অধ্যায় `"alveolus"`, ৮ম অধ্যায় `"nephron"`, ৯ম অধ্যায় `"synovial_joint"`, ১০ম অধ্যায় `"neuron"`, ১১শ অধ্যায় `"ideal_flower"`, ১২শ অধ্যায় `"dna_helix"`, ১৩শ অধ্যায় `"energy_pyramid"`, ১৪শ অধ্যায় `"recombinant_dna"`
     - প্রশ্নে নির্দিষ্ট সংখ্যা বা মান (যেমন $10\text{ m/s}$, $5\text{ s}$, $F_1=20\text{ N}$) দেখাতে হলে প্রিসেটের বদলে `'stimulus_diagram_code'`-এ সংক্ষিপ্ত matplotlib কোড দাও (এটিকে অগ্রাধিকার দেওয়া হবে; লেবেল ইংরেজিতে লিখবে যাতে বক্স না আসে)। গতি অধ্যায় ছাড়া কখনোই `vt_graph` বা `st_graph` দেবে না।
   - **গ্রাফ/চিত্রসহ গণনার প্রশ্ন অবশ্যই সমাধানযোগ্য হতে হবে**: প্রশ্ন লেখার আগে নিজে সমাধান করে নিশ্চিত হও যে সঠিক উত্তর অপশনগুলোর একটি এবং প্রয়োজনীয় সব মান প্রশ্নে বা চিত্রে আছে। `vt_graph`-এ সংখ্যা লাগলে প্রশ্নের JSON-এ `"diagram_values": {"v": "20 m/s", "t_a": "5 s", "t_b": "15 s", "t_c": "20 s"}` দাও (অক্ষে মান দেখাবে), অথবা `stimulus_diagram_code`-এ অক্ষের মান লেবেল করো; মানহীন গ্রাফে কেবল ধারণাভিত্তিক প্রশ্ন (যেমন 'AB অংশে নিট বল কত?') করবে। চিত্রে বিন্দু O, A, B, C চিহ্নিত থাকে, তাই অংশ বোঝাতে 'OA, AB, BC অংশ' লিখবে। 'বাধাপ্রদানকারী বল' জিজ্ঞেস করলে ইঞ্জিন বন্ধ/শুধু ঘর্ষণ আছে এমন তথ্য এবং মন্দন বের করার মান দিতে হবে।
   - **উত্তর যাচাই ও মান**: প্রতিটি প্রশ্নের সঠিক উত্তর নিজে ধাপে ধাপে হিসাব করে `correct_option`-এর সঙ্গে মেলাবে; বহুপদী প্রশ্নে i, ii, iii প্রতিটি বিবৃতি আলাদাভাবে সত্য/মিথ্যা যাচাই করে কেবল সত্যগুলো দিয়ে সঠিক অপশন বাছবে। কোনো দুটি অপশন একই হবে না এবং কোনো প্রশ্নেই ৪টি অপশনের মধ্যে একাধিক অপশন সঠিক হবে না (যেমন পূর্ণ অভ্যন্তরীণ প্রতিফলনের দুটি শর্ত বা গতির জড়তার দুটি উদাহরণ আলাদা অপশনে দেওয়া যাবে না)। কেবল ব্যবহারকারীর বলা অধ্যায়গুলো থেকেই প্রশ্ন করবে; পার্শ্ববর্তী অন্য অধ্যায়ের প্রশ্ন ঢোকাবে না। একই ঘটনা/তথ্য থেকে ২টির বেশি প্রশ্ন করবে না। চিত্র আছে এমন প্রশ্নে চিত্র ও প্রশ্নের নাম/বিন্দু মিলিয়ে নেবে এবং প্রয়োজনীয় চিত্র ছাড়া 'চিত্রে/ঝুলন্ত গোলক' জাতীয় শব্দ লিখবে না। 'নিচের কোনটি সঠিক?' বাক্যটি একবারই থাকবে।
     - **কঠোর নিয়ম:** যে বিষয় বা অধ্যায়ের সাথে উপরের কোনো প্রিসেট চিত্রের সরাসরি সম্পর্ক নেই (যেমন বাংলা সাহিত্য, ইতিহাস, বা রসায়নের ৬ষ্ঠ অধ্যায় যেখানে তাপ প্রদানের লেখচিত্র নেই), সেখানে কখনোই অন্য অধ্যায়ের বা অন্য বিষয়ের প্রিসেট `diagram_type` জোর করে বসাবে না।
     - কখনোই `question_text`-এ "নিচের কোনটি বহুপদী সমাপ্তিসূচক প্রশ্ন?" বা "নিচের উদ্দীপকটি পড়ে ... উত্তর দাও" লিখবে না; সেখানে অবশ্যই আসল প্রশ্নবাক্য লিখবে।
     - ছক/সারণি থাকলে অবশ্যই 'stimulus_table'-এ 2D তালিকা দেবে।
- বড় বইয়ের (PDF) ক্ষেত্রে:
  ০) ব্যবহারকারী চ্যাটে কোনো Google Drive লিংক দিলে প্রথমে 'load_book_from_drive' চালিয়ে বইটি লোড ও ইনডেক্স করে নেবে।
  ১) "প্রথম অধ্যায়", "দ্বিতীয় অধ্যায়" বা অধ্যায়ের নাম বললে 'read_pdf_chapter' চালাবে।
  ২) সূচিপত্র দেখতে চাইলে 'list_pdf_chapters' এবং নির্দিষ্ট পৃষ্ঠা বললে 'read_pdf_pages' চালাবে।
  ৩) Excel ফাইল বানাতে বললে 'export_to_excel' চালাবে (১০০+ প্রশ্ন হলে ব্যাচে append_mode=True ব্যবহার করবে)।
- কেবল স্পষ্টভাবে "যা লেখা হয়েছে তা পড়" বা "পড়ে শোনাও" বললেই 'read_aloud' টুল ব্যবহার করবে।
- OMR খাতা ও উত্তরপত্রের ছবি আপলোড করে রেজাল্ট বানাতে বললে (১টি হোক বা ২০–৪০টি হোক) অবশ্যই 'batch_evaluate_omr_sheets' টুল চালাবে।
- গাণিতিক ও সেট প্রতীক, ভগ্নাংশ, ঘনমূল, পুনঃপুনিক দশমিক ও ব্যবধি লেখার সময় অবশ্যই '$ ... $'-এর ভেতরে নির্ভুল LaTeX ব্যবহার করবে (যেমন: $\emptyset$, $\cap$, $\cup$, $\subset$, $\setminus$, $\in$, $\mathbb{R}$, $\mathbb{N}$, $\mathbb{Z}$, $\infty$, $\sqrt[3]{8}$, $\frac{1}{1-x}$, $\frac{1}{\sqrt{1-x^2}}$, $\{x \in \mathbb{R} : -3 < x \leq 5\}$, $0.\dot{3}$, $0.4\dot{5}$, $\frac{\sqrt{3}}{4}a^2$)। কখনোই 'union', 'cap', 'emptyset', 'empty', 'intersect', 'inf', 'times', 'symmetric_diff', 'cuberoot', 'recurring', 'infinity' প্লেইন ইংরেজিতে লিখবে না, সেট গঠন পদ্ধতিতে অবশ্যই '{...}' রাখবে, এবং ভগ্নাংশে অবশ্যই '\frac{লব}{হর}' লিখবে।
- StudyRoom প্রশ্নব্যাংক (অত্যন্ত গুরুত্বপূর্ণ):
  ১) ব্যবহারকারী StudyRoom/প্রশ্নব্যাংকের কোনো ব্যাংক, অধ্যায় বা টপিকের প্রশ্ন দেখতে চাইলে 'fetch_studyroom_data' চালাবে। টপিক জানা না থাকলে আগে resource='topics' দিয়ে সঠিক topic_id বা path খুঁজবে।
  ২) নতুন প্রশ্ন আপলোড করতে হলে 'upload_to_studyroom' চালাবে। topic_name অবশ্যই 'বিষয় — অধ্যায়' পথসহ হবে অথবা can_upload=true টপিকের topic_id দেবে; টপিক নিজে আন্দাজ বা তৈরি করবে না। ব্যবহারকারীর বলা অধ্যায়/টপিকের বাইরের প্রশ্ন বানাবে না।
  ৩) আপলোডের পর স্পষ্ট জানাবে যে প্রশ্নগুলো অ্যাডমিন অনুমোদনের আগে লাইভ হবে না; ডুপ্লিকেট বাদ পড়লে বা চিত্র বাদ গেলে সেটিও জানাবে। টুল সফল না হলে আপলোড হয়েছে বলে দাবি করবে না।
"""

_app_pw = get_secret("APP_PASSWORD")
if _app_pw and not st.session_state.get("_authed"):
    st.title("🔒 StudyRoom Agent")
    _pw_in = st.text_input("পাসওয়ার্ড", type="password")
    if st.button("প্রবেশ করুন", type="primary"):
        if hmac.compare_digest(_pw_in.encode("utf-8"), _app_pw.encode("utf-8")):
            st.session_state["_authed"] = True
            st.rerun()
        else:
            st.error("পাসওয়ার্ড সঠিক নয়।")
    st.stop()

api_key = get_secret("GEMINI_API_KEY")
if not api_key:
    st.error(
        "⚠️ GEMINI_API_KEY পাওয়া যায়নি! "
        "Streamlit Cloud-এর Settings → Secrets-এ `GEMINI_API_KEY` যুক্ত করুন।"
    )
    st.stop()

if "client" not in st.session_state:
    st.session_state.client = genai.Client(api_key=api_key, http_options=types.HttpOptions(timeout=75000))

def _get_agent_chat_config():
    return types.GenerateContentConfig(
        system_instruction=agent_instruction,
        tools=[
            create_board_exam_paper,
            batch_evaluate_omr_sheets,
            load_book_from_drive,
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
        automatic_function_calling=types.AutomaticFunctionCallingConfig(
            maximum_remote_calls=10,
        ),
    )


def _create_agent_chat(model_name: str, history=None):
    kwargs = {"model": model_name, "config": _get_agent_chat_config()}
    if history:
        kwargs["history"] = history
    return st.session_state.client.chats.create(**kwargs)


def _build_preserved_context_banner() -> str:
    """ব্যাকআপ মডেলে সুইচ করার সময় পঠিত অধ্যায় ও সাম্প্রতিক নির্দেশনা সুরক্ষিত রাখার কনটেক্সট তৈরি করে।"""
    parts = []
    recent_msgs = st.session_state.get("messages", [])[-4:]
    if recent_msgs:
        hist_lines = []
        for m in recent_msgs:
            role_lbl = "ব্যবহারকারী" if m.get("role") == "user" else "সহকারী"
            txt_snip = (m.get("content") or "").strip()[:350]
            if txt_snip:
                hist_lines.append(f"- {role_lbl}: {txt_snip}")
        if hist_lines:
            parts.append("=== সাম্প্রতিক কথোপকথন (হিস্ট্রি-সুরক্ষা) ===\n" + "\n".join(hist_lines))

    ch_lbl = st.session_state.get("last_read_chapter_label") or st.session_state.get("requested_chapter_target") or ""
    ch_txt = _chapter_context(24000)
    if ch_txt:
        parts.append(f"=== পঠিত অধ্যায়ের পাঠ্যাংশ ({ch_lbl}) — কেবল এখান থেকেই প্রশ্ন বানাবে ===\n{ch_txt}")

    return "\n\n".join(parts)


def _send_chat_with_fallback(payload):
    """বর্তমান মডেলে 503/429/404 ত্রুটি এলে হিস্ট্রি ও পঠিত অধ্যায়ের টেক্সট সুরক্ষিত রেখে সচল ব্যাকআপ মডেলে সুইচ করে।"""
    avail_models = _get_fallback_models(st.session_state.get("client"))
    cur_model = st.session_state.get("active_model_name")
    if not cur_model or cur_model not in avail_models:
        cur_model = avail_models[0]
        st.session_state["active_model_name"] = cur_model
    ordered_models = [cur_model] + [m for m in avail_models if m != cur_model]
    last_err = None

    for m_idx, m_name in enumerate(ordered_models):
        send_payload = payload
        if m_idx > 0:
            # ভিন্ন মডেলে সুইচ করলে thought_signature ত্রুটি এড়িয়ে টেক্সট-হিস্ট্রি ও পঠিত অধ্যায় সুরক্ষিত রাখা
            try:
                st.session_state.chat = _create_agent_chat(m_name, history=None)
                st.session_state["active_model_name"] = m_name
                _err_tag = "সার্ভার ব্যস্ত (503)"
                if last_err is not None:
                    _es = str(last_err)
                    if "429" in _es or "RESOURCE_EXHAUSTED" in _es:
                        _err_tag = "কোটা/রেট লিমিট (429)"
                    elif "404" in _es or "NOT_FOUND" in _es:
                        _err_tag = "মডেল পাওয়া যায়নি (404)"
                    elif "503" in _es or "UNAVAILABLE" in _es:
                        _err_tag = "সার্ভার ব্যস্ত (503)"
                    else:
                        _err_tag = _es[:60]
                log_tool(f"🔄 অটো-ফলব্যাক ({_err_tag}): `{m_name}` মডেলে সুইচ করা হয়েছে")
                ctx_banner = _build_preserved_context_banner()
                if ctx_banner:
                    if isinstance(payload, list):
                        send_payload = [ctx_banner + "\n\n=== বর্তমান অনুরোধ ==="] + list(payload)
                    else:
                        send_payload = f"{ctx_banner}\n\n=== বর্তমান অনুরোধ ===\n{payload}"
            except Exception as ce:
                last_err = ce
                continue

        for attempt in range(1, 3):
            try:
                return st.session_state.chat.send_message(send_payload)
            except errors.ServerError as e:
                last_err = e
                if attempt < 2:
                    time.sleep(1.0)
            except errors.ClientError as e:
                last_err = e
                err_s = str(e)
                if "404" in err_s or "NOT_FOUND" in err_s:
                    _evict_404_model(m_name)
                    break
                if "429" in err_s or "RESOURCE_EXHAUSTED" in err_s:
                    _deprioritize_429_model(m_name)
                    break  # পরের ব্যাকআপ মডেলে যাও
                raise

    if last_err:
        raise last_err
    raise RuntimeError("All models failed.")


if "active_model_name" not in st.session_state:
    st.session_state["active_model_name"] = _get_fallback_models(st.session_state.client)[0]

if "chat" not in st.session_state:
    st.session_state.chat = _create_agent_chat(st.session_state["active_model_name"])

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


def render_email_cards(email_list: list, key_prefix: str = "em"):
    for e_idx, em in enumerate(email_list):
        status = (
            "✅ পাঠানো হয়েছে (Sent)"
            if em.get("sent")
            else "📝 ইমেল খসড়া (Draft — আপনি 'পাঠান' না চাপা পর্যন্ত যাবে না)"
        )
        with st.container(border=True):
            st.caption(status)
            st.markdown(f"**প্রাপক (To):** `{em.get('to', '')}`")
            st.markdown(f"**বিষয় (Subject):** {em.get('subject', '')}")
            st.divider()
            st.text(em.get("body", ""))
            if not em.get("sent"):
                if st.button("📤 পাঠান", type="primary", key=f"{key_prefix}_send_{e_idx}"):
                    ok, err_msg = _send_draft_email(em)
                    if ok:
                        em["sent"] = True
                        st.rerun()
                    else:
                        st.error(err_msg)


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


def _extract_requested_q_count(req_text: str) -> int | None:
    """ব্যবহারকারীর প্রম্পট থেকে কাঙ্ক্ষিত মোট প্রশ্ন সংখ্যা (যেমন ২৫, ৩০, ৫০) বের করে।"""
    norm = unicodedata.normalize("NFC", req_text or "").translate(_BN_DIGITS_MAP)
    patterns = [
        r"ঠিক\s*(\d+)\s*টি\s*প্রশ্ন",
        r"full_marks\s*=\s*['\"](\d+)['\"]",
        r"পূর্ণমান\s*[:—\-]\s*\[?(\d+)\]?",
        r"(\d+)\s*টি\s*(?:সম্পূর্ণ\s*নতুন\s*)?(?:মানসম্মত\s*)?(?:বহুনির্বাচনি\s*)?প্রশ্ন",
    ]
    for pat in patterns:
        m = re.search(pat, norm)
        if m:
            val = int(m.group(1))
            if 5 <= val <= 250:
                return val
    return None


def _count_total_stored_paper_questions() -> int:
    papers = st.session_state.get("active_exam_papers") or {}
    return sum(len(v.get("questions") or []) for v in papers.values() if isinstance(v, dict))


def _force_board_paper_tool_call(batch_cmd: str, user_req_str: str) -> str:
    """মডেল টুল কল না করে নকল ডাউনলোড লিংক লিখে দিলে FunctionCallingConfig(mode='ANY')
    দিয়ে সরাসরি `create_board_exam_paper` (এবং প্রয়োজনে অধ্যায় পড়ার টুল) কল করতে বাধ্য করে
    এবং কোনো ভ্যালিডেশন ত্রুটি এলে স্বয়ংক্রিয়ভাবে সংশোধনসহ পুনরায় চেষ্টা করে।
    """
    client = st.session_state.get("client")
    if client is None:
        return ""

    # যদি PDF বই লোড থাকে কিন্তু এখনো পড়া না হয়ে থাকে এবং StudyRoom প্রশ্নব্যাংক ব্যবহৃত না হয়, তবে প্রম্পট থেকে অধ্যায় পড়ে নেওয়া
    _req_low = (user_req_str or "").lower()
    _is_sr_req = (
        bool(st.session_state.get("sr_scope"))
        or bool(st.session_state.get("_sr_api_used"))
        or bool(st.session_state.get("_sr_fetched_questions"))
        or any(k in _req_low for k in ("studyroom", "প্রশ্নব্যাংক", "fetch_studyroom", "upload_to_studyroom"))
    )
    if not _is_sr_req and _find_pdf_doc() is not None and len((st.session_state.get("last_read_chapter_text") or "").strip()) < 120:
        m_ch_hint = re.search(r"([০-৯0-9]+(?:ম|য়|য়|র্থ|ষ্ঠ|শ|তম)?\s*অধ্যায়|অধ্যায়\s*[-–:]?\s*[০-৯0-9]+|chapter\s*[0-9]+)", user_req_str or "", re.IGNORECASE)
        if m_ch_hint:
            try:
                read_pdf_chapter(m_ch_hint.group(1))
            except Exception:
                pass

    ctx_banner = _build_preserved_context_banner()
    base_prompt = (
        (f"{ctx_banner}\n\n" if ctx_banner else "")
        + f"=== ব্যবহারকারীর মূল অনুরোধ ===\n{user_req_str[:4000]}\n\n"
        + f"=== বাধ্যতামূলক নির্দেশনা ===\n{batch_cmd}"
    )

    need_reader_tools = (
        not _is_sr_req
        and _find_pdf_doc() is not None
        and len((st.session_state.get("last_read_chapter_text") or "").strip()) < 120
    )
    allowed_tools_list = (
        [create_board_exam_paper, read_pdf_chapter, read_pdf_pages, list_pdf_chapters]
        if need_reader_tools
        else [create_board_exam_paper]
    )
    allowed_names = [fn.__name__ for fn in allowed_tools_list]

    force_cfg = types.GenerateContentConfig(
        system_instruction=agent_instruction,
        tools=allowed_tools_list,
        tool_config=types.ToolConfig(
            function_calling_config=types.FunctionCallingConfig(
                mode="ANY",
                allowed_function_names=allowed_names,
            )
        ),
        temperature=0.2,
    )

    tool_dispatch = {
        "create_board_exam_paper": create_board_exam_paper,
        "read_pdf_chapter": read_pdf_chapter,
        "read_pdf_pages": read_pdf_pages,
        "list_pdf_chapters": list_pdf_chapters,
    }

    attempt_prompt = base_prompt
    last_out = ""
    for tool_try in range(1, 4):
        before_q = _count_total_stored_paper_questions()
        resp = _generate_content_with_fallback(client, contents=attempt_prompt, config=force_cfg)
        after_sdk_q = _count_total_stored_paper_questions()
        if after_sdk_q > before_q:
            return f"সফলভাবে মোট {to_bn_num(after_sdk_q)}টি প্রশ্ন Word (.docx) ফাইলে সংরক্ষিত হয়েছে।"

        fcs = getattr(resp, "function_calls", None) or []
        tool_outputs = []
        for fc in fcs:
            fc_name = getattr(fc, "name", "")
            if fc_name in tool_dispatch:
                fc_args = dict(getattr(fc, "args", None) or {})
                try:
                    out_msg = tool_dispatch[fc_name](**fc_args)
                    tool_outputs.append(str(out_msg))
                except Exception as te:
                    tool_outputs.append(f"ত্রুটি: {te}")

        after_manual_q = _count_total_stored_paper_questions()
        last_out = "\n".join(tool_outputs) if tool_outputs else (getattr(resp, "text", None) or "").strip()
        if after_manual_q > before_q:
            return last_out

        # টুল ভ্যালিডেশন ত্রুটি দিলে সংশোধন নির্দেশনাসহ রিট্রাই করা
        if tool_try < 3 and last_out:
            attempt_prompt = (
                f"{base_prompt}\n\n"
                f"=== পূর্ববর্তী প্রচেষ্টার ত্রুটি (অবশ্যই সংশোধন করে আবার টুল কল করো) ===\n{last_out}"
            )
            time.sleep(1.0)
        else:
            break

    return last_out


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

    _sc = st.session_state.get("sr_scope")
    if _sc:
        _clause = (
            f"[সক্রিয় StudyRoom সীমা: ব্যাংক '{_sc.get('bank')}', টপিক '{_sc.get('path')}'"
            f"{' (topic_id=' + str(_sc['topic_id']) + ')' if _sc.get('topic_id') else ''}। "
            "প্রশ্ন তৈরি বা আপলোড করলে কেবল এই সীমার ভেতরের পাঠ্যবিষয় থেকে করবে; অন্য অধ্যায়/টপিকের প্রশ্ন আনবে না।]\n"
        )
        if isinstance(final_payload, list):
            final_payload = final_payload + [_clause]
        else:
            final_payload = _clause + str(final_payload)

    with st.chat_message("assistant"):
        st.session_state.current_tools = []
        st.session_state["_sr_fetched_questions"] = False
        st.session_state["_sr_api_used"] = False
        st.session_state["_grounding_retries"] = 0
        st.session_state["_bp_retries"] = 0
        st.session_state["_turn_chapters"] = {}
        st.session_state["_ch_scope_retries"] = 0
        st.session_state.current_images = []
        st.session_state.current_docx = []
        st.session_state.current_xlsx = []
        st.session_state.current_emails = []
        st.session_state.current_websites = []
        st.session_state.current_videos = []
        st.session_state.current_whatsapp = []
        st.session_state.current_tts_bytes = None

        user_req_str = str(display_user_text or "") + " " + (str(payload) if isinstance(payload, str) else "")
        st.session_state["_active_user_req"] = user_req_str
        wants_board_paper = any(
            kw in user_req_str
            for kw in ("create_board_exam_paper", "প্রশ্নপত্র", "প্রশ্ন তৈরি", "Word প্রশ্নপত্র", "Word ফাইল", ".docx")
        ) and any(
            kw in user_req_str
            for kw in ("প্রশ্ন", "MCQ", "বহুনির্বাচনি", "কলাম", "create_board_exam_paper", "প্রশ্নপত্র")
        )

        with st.spinner("কাজ চলছে..."):
            reply = ""
            send_succeeded = False
            try:
                response = _send_chat_with_fallback(final_payload)
                reply = response.text or ""
                send_succeeded = True
            except errors.ServerError:
                reply = (
                    "⚠️ সবগুলো সার্ভার (প্রাথমিক ও ব্যাকআপ) সাময়িকভাবে ব্যস্ত আছে (503)। "
                    "কয়েক সেকেন্ড পর বা **'🔄 নতুন সেশন শুরু করুন'** চেপে আবার চেষ্টা করুন।"
                )
            except errors.ClientError as e:
                err_str = str(e)
                avail_str = ", ".join(_get_fallback_models(st.session_state.get("client")))
                if "429" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                    reply = (
                        "⚠️ API কোটা বা রিকোয়েস্ট সীমা (429 / RESOURCE_EXHAUSTED) সাময়িকভাবে পূর্ণ হয়েছে। "
                        "একটু অপেক্ষা করে বা সাইডবারের **'🔄 নতুন সেশন শুরু করুন'** চাপুন।\n\n"
                        f"**বিস্তারিত:** `{err_str[:300]}`"
                    )
                elif "404" in err_str or "NOT_FOUND" in err_str:
                    # নতুন করে মডেল তালিকা রিফ্রেশ করার সুযোগ রাখা
                    st.session_state.pop("available_models", None)
                    reply = (
                        "⚠️ নির্বাচিত Gemini মডেলটি এই API Key-তে পাওয়া যায়নি (404 NOT_FOUND)।\n\n"
                        f"**চেষ্টা করা মডেলসমূহ:** `{avail_str}`\n"
                        f"**বিস্তারিত:** `{err_str[:350]}`\n\n"
                        "সাইডবারের **'🔄 নতুন সেশন শুরু করুন'** চেপে আবার চেষ্টা করুন।"
                    )
                else:
                    reply = (
                        "⚠️ অনুরোধটি প্রক্রিয়া করার সময় একটি ClientError ঘটেছে:\n\n"
                        f"`{err_str[:450]}`\n\n"
                        "দয়া করে সংক্ষেপে বা নতুন সেশনে আবার চেষ্টা করুন।"
                    )

            # প্রথম কল সফল হওয়ার পরও যদি প্রশ্নপত্র তৈরির ক্ষেত্রে টুল কল না হয়ে থাকে, তবে mode="ANY" দিয়ে বাধ্যতামূলকভাবে টুল কল করানো
            if send_succeeded and wants_board_paper and not st.session_state.current_docx:
                _fb_total = _extract_requested_q_count(user_req_str) or 25
                _fb_b1 = min(15, _fb_total)
                _fb_b2 = max(0, _fb_total - _fb_b1)
                _fb_batches = [(1, False, _fb_b1)] + ([(2, True, _fb_b2)] if _fb_b2 > 0 else [])
                log_tool("⚙️ টুল-কল নিশ্চিতকরণ: সরাসরি Word (.docx) ফাইল তৈরির জন্য টুল কল করা হচ্ছে...")
                for batch_no, mode_flag, b_sz in _fb_batches:
                    if batch_no == 2 and not st.session_state.current_docx:
                        break
                    batch_cmd = (
                        f"এখনই 'create_board_exam_paper' টুল কল করে এই ব্যাচের {b_sz}টি বহুনির্বাচনি প্রশ্ন "
                        f"(মোট {_fb_total}টি প্রশ্নের লক্ষ্যমাত্রা; ১৫–২০ প্রশ্নে ২টি ও ২৫–৩০ প্রশ্নে ৩টি ভিন্ন চিত্রযুক্ত প্রশ্নসহ) "
                        f"append_mode={mode_flag} দিয়ে যুক্ত করো (কোনো নকল লিংক বা HTML লিখবে না; সরাসরি টুল কল করবে)।"
                    )
                    try:
                        forced_out = _force_board_paper_tool_call(batch_cmd, user_req_str)
                        if forced_out:
                            reply = forced_out
                    except (errors.ServerError, errors.ClientError):
                        time.sleep(2)
                        break

            # অটো-ব্যাচ কমপ্লিশন লুপ: ১ম ব্যাচে ১৩/১৫টি প্রশ্ন দিয়ে থেমে গেলে বাকি প্রশ্ন স্বয়ংক্রিয়ভাবে append_mode=True দিয়ে পূর্ণ করা
            if send_succeeded and wants_board_paper and st.session_state.current_docx:
                target_q_count = _extract_requested_q_count(user_req_str)
                if target_q_count:
                    latest_doc_name = st.session_state.current_docx[-1]
                    papers_store = st.session_state.get("active_exam_papers", {})
                    _turn_deadline = time.monotonic() + 180.0
                    for _cont_try in range(4):
                        if time.monotonic() > _turn_deadline:
                            log_tool("⏱️ সময়সীমা (৩ মিনিট) পূর্ণ হওয়ায় অবশিষ্ট ব্যাচ পরবর্তী ধাপে রাখা হয়েছে")
                            break
                        st_obj = papers_store.get(latest_doc_name)
                        if not st_obj:
                            break
                        cur_cnt = len(st_obj.get("questions") or [])
                        if cur_cnt >= target_q_count:
                            break
                        remaining = target_q_count - cur_cnt
                        next_batch = min(remaining, 20)
                        subj_hint = st_obj.get("subject_name", "")
                        existing_qs_preview = "; ".join(
                            f"{to_bn_num(qi)}. {(x.get('question_text') or '')[:55]}"
                            for qi, x in enumerate(st_obj.get("questions") or [], start=1)
                        )
                        cached_ch_txt = _chapter_context(24000)
                        ch_grounding = (
                            f"\n\n=== নিচের পাঠ্যাংশ থেকেই কেবল নতুন প্রশ্ন বানাবে (বাইরের কোনো তথ্য নয়) ===\n{cached_ch_txt}"
                            if cached_ch_txt
                            else " প্রয়োজনে `read_pdf_chapter` দিয়ে অধ্যায়টি পড়ে নেবে।"
                        )
                        cur_diag_cnt = sum(
                            1 for x in (st_obj.get("questions") or [])
                            if str(x.get("diagram_type") or "").strip() or str(x.get("stimulus_diagram_code") or "").strip()
                        )
                        cur_roman_cnt = sum(
                            1 for x in (st_obj.get("questions") or [])
                            if x.get("roman_statements") and len(x["roman_statements"]) >= 3
                        )
                        req_roman_target = 4 if target_q_count >= 25 else (3 if target_q_count >= 18 else 2)
                        need_more_romans = max(0, req_roman_target - cur_roman_cnt)
                        roman_push = (
                            f" এখন পর্যন্ত মাত্র {cur_roman_cnt}টি বহুপদী প্রশ্ন (i, ii, iii) হয়েছে (মোট {target_q_count}টি প্রশ্নে কমপক্ষে {req_roman_target}টি বাধ্যতামূলক)—"
                            f"তাই এই ব্যাচে অবশ্যই আরও {need_more_romans}টি বহুপদী প্রশ্ন (`roman_statements`: ['i. ...', 'ii. ...', 'iii. ...'] সহ) যুক্ত করবে।"
                            if need_more_romans > 0
                            else ""
                        )
                        req_diag_target = _required_diagram_count(target_q_count, subj_hint)
                        used_dts = [str(x.get("diagram_type") or "").strip() for x in (st_obj.get("questions") or []) if x.get("diagram_type")]
                        need_more_diags = max(0, req_diag_target - cur_diag_cnt)
                        diag_push = (
                            f" এখন পর্যন্ত মাত্র {cur_diag_cnt}টি চিত্রযুক্ত প্রশ্ন হয়েছে (মোট {target_q_count}টি প্রশ্নের জন্য {req_diag_target}টি ভিন্ন চিত্র প্রয়োজন)—"
                            f"তাই এই ব্যাচে অবশ্যই আরও {need_more_diags}টি ভিন্ন চিত্রযুক্ত উদ্দীপক প্রশ্ন যুক্ত করবে (আগের ব্যবহৃত {used_dts} ও তাদের বিষয়বস্তু বাদ দিয়ে সম্পূর্ণ ভিন্ন প্রিসেট `diagram_type` বা কাস্টম `stimulus_diagram_code` ব্যবহার করবে)।"
                            if need_more_diags > 0
                            else (f" (সতর্কতা: আগের ব্যবহৃত {used_dts} চিত্র বা একই বিষয়বস্তু আর পুনরাবৃত্তি করবে না।)" if used_dts else "")
                        )
                        cont_cmd = (
                            f"বিষয়: {subj_hint} | ফাইল: '{latest_doc_name}'। "
                            f"বর্তমানে এই ফাইলে মাত্র {cur_cnt}টি প্রশ্ন যুক্ত হয়েছে, কিন্তু মোট {target_q_count}টি প্রশ্ন প্রয়োজন। "
                            f"এখনই একই filename='{latest_doc_name}' দিয়ে `create_board_exam_paper` টুল কল করে "
                            f"বাকি {next_batch}টি সম্পূর্ণ নতুন বহুনির্বাচনি প্রশ্ন (আগের প্রশ্নগুলোর পুনরাবৃত্তি না করে, "
                            f"বইয়ের হুবহু পরিভাষা ও প্রাসঙ্গিক উদ্দীপকসহ) `append_mode=True` দিয়ে যুক্ত করো।{roman_push}{diag_push} "
                            f"আগের প্রশ্নগুলোর সংক্ষিপ্ত তালিকা: {existing_qs_preview}{ch_grounding}"
                        )
                        try:
                            c_resp = _send_chat_with_fallback(cont_cmd)
                            if c_resp and c_resp.text:
                                reply = c_resp.text
                        except (errors.ServerError, errors.ClientError):
                            time.sleep(2)
                            break
                        new_cnt = len((papers_store.get(latest_doc_name) or {}).get("questions") or [])
                        if new_cnt <= cur_cnt:
                            break
                    # যদি ডুপ্লিকেট বাদ পড়ার কারণে কাঙ্ক্ষিত সংখ্যার ১-৩টি প্রশ্ন কম থাকে, তবে mode='ANY' দিয়ে ঠিক বাকি কয়টি পূর্ণ করা
                    _st_after = papers_store.get(latest_doc_name)
                    if _st_after:
                        _cur_after = len(_st_after.get("questions") or [])
                        if 0 < (target_q_count - _cur_after) <= 5:
                            _miss_n = target_q_count - _cur_after
                            _prev_short = "; ".join(
                                f"{to_bn_num(qi)}. {(x.get('question_text') or '')[:45]}"
                                for qi, x in enumerate(_st_after.get("questions") or [], start=1)
                            )
                            _fill_cmd = (
                                f"এখনই filename='{latest_doc_name}' এবং append_mode=True দিয়ে `create_board_exam_paper` টুল কল করে "
                                f"ঠিক {to_bn_num(_miss_n)}টি ({_miss_n}টি) সম্পূর্ণ নতুন বহুনির্বাচনি প্রশ্ন যুক্ত করো যাতে মোট প্রশ্ন {to_bn_num(target_q_count)}টি পূর্ণ হয়। "
                                f"আগের প্রশ্নগুলোর পুনরাবৃত্তি করবে না: {_prev_short}"
                            )
                            try:
                                _force_board_paper_tool_call(_fill_cmd, user_req_str)
                            except Exception:
                                pass
                    # যদি কাঙ্ক্ষিত সংখ্যার ১-২টি কম হয়ে লুপ শেষ হয় তবুও চূড়ান্ত উত্তরমালা অডিট নিশ্চিত করা
                    _fin_st = papers_store.get(latest_doc_name)
                    if _fin_st and not _fin_st.get("_audited_done") and _fin_st.get("questions"):
                        _f_cnt = _audit_and_fix_answer_key(_fin_st["questions"], _fin_st.get("subject_name", ""))
                        _fin_st["_audited_done"] = True
                        if _f_cnt > 0:
                            _deduplicate_question_options(_fin_st["questions"])
                            log_tool(f"✅ উত্তরমালা অডিটর: {to_bn_num(_f_cnt)}টি প্রশ্নের উত্তর স্বয়ংক্রিয়ভাবে যাচাই ও সংশোধন করা হয়েছে")
                        _render_board_docx_from_state(latest_doc_name, _fin_st)

        if send_succeeded and "create_board_exam_paper" in user_req_str and not st.session_state.current_docx:
            reply = "⚠️ প্রশ্নপত্রের ফাইল তৈরি হয়নি, তাই ডাউনলোড বাটন নেই। আবার চেষ্টা করুন।"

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
            render_email_cards(created_emails, f"live_{len(st.session_state.messages)}")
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

        if created_emails or any(
            "সংরক্ষণ টুল" in t
            or "Word এক্সপোর্ট টুল" in t
            or "বোর্ড মডেল টেস্ট পেপার" in t
            or "Excel এক্সপোর্ট টুল" in t
            or "কন্টাক্ট সেভ" in t
            for t in used_tools
        ):
            st.rerun()


def _sr_split_path(path: str, title: str = "") -> list[str]:
    p = (path or title or "").strip()
    parts = [x.strip() for x in re.split(r"\s*>\s*|\s+[—–]\s+", p) if x.strip()]
    return parts or ([title.strip()] if title else [])


_SR_ORDER_FIELDS = ("sort_order", "display_order", "order", "position", "sequence", "serial", "priority", "sort", "ordering")


def _sr_order_val(t: dict):
    """API-র সারিতে অ্যাডমিন প্যানেলের ড্র্যাগ-অর্ডার সংক্রান্ত সংখ্যা থাকলে তা ফেরত দেয়।"""
    for f in _SR_ORDER_FIELDS:
        v = t.get(f)
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return float(v)
        if isinstance(v, str) and v.strip().lstrip("-").replace(".", "", 1).isdigit():
            return float(v)
    return None


# API-তে ড্র্যাগ-অর্ডার ফিল্ড নেই, তাই অ্যাডমিন প্যানেলের ক্রম এখানে হাতে দেওয়া হলো।
# নতুন নাম যোগ করতে বা ক্রম বদলাতে শুধু এই তালিকা সম্পাদনা করুন (ফাঁকা/হাইফেন যেমনই থাকুক, মিলে যাবে)।
_SR_CUSTOM_ORDER = [
    "ষষ্ঠ শ্রেণি", "সপ্তম শ্রেণি", "অষ্টম শ্রেণি",
    "মাধ্যমিক (নবম-দশম)", "উচ্চ মাধ্যমিক (একাদশ - দ্বাদশ)",
    "বাধ্যতামূলক বিষয়", "বিজ্ঞান", "ব্যবসায় শিক্ষা", "মানবিক", "টেস্ট পেপার",
]


def _sr_norm(name: str) -> str:
    return re.sub(r"[\s\-–—]", "", name or "")


_SR_CUSTOM_RANK = {_sr_norm(n): i for i, n in enumerate(_SR_CUSTOM_ORDER)}
_BN_DIGITS = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")


def _sr_opt_key(name: str, info: list):
    """ড্রপডাউন অপশনের ক্রম: ১) হাতে দেওয়া তালিকা ২) API-র অর্ডার ফিল্ড ৩) শুরুর সংখ্যা (১ম, ২য়...) ৪) API-র ক্রম।"""
    r = _SR_CUSTOM_RANK.get(_sr_norm(name))
    if r is not None:
        return (0, r, 0)
    if info[0] is not None:
        return (1, info[0], info[1])
    m = re.match(r"\s*([০-৯0-9]+)", name)
    if m:
        return (2, int(m.group(1).translate(_BN_DIGITS)), info[1])
    return (3, 0, info[1])


def _sr_get_banks() -> tuple[list[dict], str]:
    cached = st.session_state.get("sr_banks")
    if cached is not None:
        return cached, ""
    data, err = _sr_call("GET", "fetch", params={"resource": "banks", "limit": 50})
    if err:
        return [], err
    banks = [b for b in (data or {}).get("data", []) if isinstance(b, dict)]
    st.session_state["sr_banks"] = banks
    return banks, ""


_SR_CACHE_FILE = os.path.join(tempfile.gettempdir(), "sr_topics_cache.json")
_SR_CACHE_TTL = 12 * 3600  # ১২ ঘণ্টা


def _sr_cache_read(bank_title: str):
    try:
        with open(_SR_CACHE_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        entry = data.get(bank_title)
        if entry and time.time() - float(entry.get("ts", 0)) < _SR_CACHE_TTL and entry.get("topics"):
            return entry["topics"]
    except Exception:
        pass
    return None


def _sr_cache_write(bank_title: str, topics: list):
    try:
        try:
            with open(_SR_CACHE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception:
            data = {}
        data[bank_title] = {"ts": time.time(), "topics": topics}
        tmp = _SR_CACHE_FILE + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False)
        os.replace(tmp, _SR_CACHE_FILE)
    except Exception:
        pass


def _sr_fetch_topic_page(bank_title: str, page: int):
    data, err = None, ""
    for attempt in range(5):
        data, err = _sr_call(
            "GET", "fetch",
            params={"resource": "topics", "bank_name": bank_title, "limit": 50, "page": page},
        )
        # সার্ভার 'Too Many Attempts' (429) দিলে অপেক্ষা করে আবার চেষ্টা
        if err and ("429" in err or "Too Many" in err):
            time.sleep(1.5 * (attempt + 1))
            continue
        break
    rows = [r for r in (data or {}).get("data", []) if isinstance(r, dict)] if not err else []
    return page, rows, err


def _sr_get_topics(bank_title: str, refresh: bool = False) -> tuple[list[dict], str]:
    """টপিক তালিকা: ১) সেশন ক্যাশ ২) ডিস্ক ক্যাশ (১২ ঘণ্টা) ৩) নইলে API থেকে ৩টি পেজ করে সমান্তরালে আনে।"""
    store = st.session_state.setdefault("sr_topics", {})
    partial_flags = st.session_state.setdefault("sr_topics_partial", {})
    if bank_title in store and not refresh:
        return store[bank_title], ""
    if not refresh:
        cached = _sr_cache_read(bank_title)
        if cached:
            store[bank_title] = cached
            partial_flags.pop(bank_title, None)
            return cached, ""

    topics: list[dict] = []
    seen_ids: set = set()
    wave = 3
    page = 1
    finished = False
    partial = False
    with concurrent.futures.ThreadPoolExecutor(max_workers=wave) as ex:
        while page <= 400 and not finished:
            results = list(ex.map(lambda pg: _sr_fetch_topic_page(bank_title, pg), range(page, page + wave)))
            for pg, rows, err in results:
                if err:
                    if pg == 1 and not topics:
                        return [], err
                    partial = True
                    finished = True
                    break
                new_rows = [r for r in rows if r.get("id") not in seen_ids]
                if not new_rows:
                    finished = True
                    break
                for r in new_rows:
                    seen_ids.add(r.get("id"))
                topics.extend(new_rows)
                if len(rows) < 50:
                    finished = True
                    break
            page += wave
            time.sleep(0.3)
    store[bank_title] = topics
    if partial:
        partial_flags[bank_title] = True  # অসম্পূর্ণ তালিকা ডিস্কে সেভ করা হয় না
    else:
        partial_flags.pop(bank_title, None)
        if topics:
            _sr_cache_write(bank_title, topics)
    return topics, ""


def _sr_build_multi_paper(multi: list, total: int, header: dict) -> tuple[str, str]:
    """AI মডেল ছাড়াই ব্যাংকের প্রশ্ন দিয়ে সমান ভাগে প্রশ্নপত্র বানায়। (ফাইলের নাম, বার্তা) ফেরত দেয়।"""
    pools, seen = [], set()
    for m in multi:
        pool = []
        for tid in m["ids"]:
            data, err = _sr_call("GET", "fetch", params={"resource": "questions", "bank_name": m["bank"], "topic_id": int(tid), "limit": 50, "page": 1})
            if err:
                return "", err
            if not isinstance(data, dict) or data.get("status") != "success":
                return "", "StudyRoom API অপ্রত্যাশিত উত্তর দিয়েছে।"
            for q in data.get("data") or []:
                item = {
                    "question_text": _sr_plain(q.get("question_text")),
                    "stimulus_text": _sr_plain(q.get("stimulus")),
                    "options": {k: _sr_plain(q.get("option_" + e)) for k, e in zip("কখগঘ", "abcd")},
                    "correct_option": str(q.get("correct_option") or "").strip(),
                    "explanation": _sr_plain(q.get("explanation")),
                }
                n = _normalize_question_dict(item, 1)
                text, opts = n["question_text"], [str(x) for x in n["options"]]
                keys = {_opt_dup_norm_key(x) for x in opts}
                # বিবৃতি ছাড়া বহুপদী বা বিদেশি অক্ষরযুক্ত প্রশ্ন বাদ, নইলে পুরো পেপার আটকে যায়
                broken_roman = not n["roman_statements"] and any("i ও ii" in x or "i, ii ও iii" in x for x in opts)
                foreign = re.search(r"[\u4e00-\u9fff\u0400-\u04ff\u0900-\u0963\u0966-\u097f\u0600-\u06ff]", " ".join([text, n["stimulus_text"], *opts]))
                sig = re.sub(r"\s+", "", item["question_text"]).lower()
                # কেবল অসম্পূর্ণ বা ছবিহীন ত্রুটিপূর্ণ প্রশ্ন বাদ (সঠিক বহুপদী ও উদ্দীপক প্রশ্ন সংরক্ষিত থাকবে)
                if (not text or broken_roman or foreign or sig in seen or not all(x.strip() for x in opts) or len(keys) < 4
                        or "[ছবি]" in json.dumps(item, ensure_ascii=False)
                        or ("উদ্দীপক" in text and not n["stimulus_text"])
                        or not re.search(r"[\u0980-\u09FF]", text)):
                    continue
                seen.add(sig)
                pool.append(item)
        random.shuffle(pool)
        pools.append(pool)

    chosen = [[] for _ in pools]
    count = 0
    while count < total and any(pools):
        for i, pool in enumerate(pools):
            if pool and count < total:
                chosen[i].append(pool.pop())
                count += 1
    questions = [q for group in chosen for q in group]
    if not questions:
        return "", "বাছাই করা অধ্যায়গুলোতে ব্যবহারযোগ্য কোনো প্রশ্ন পাওয়া যায়নি।"

    name = f"question_paper_{int(time.time())}.docx"
    st.session_state.setdefault("current_tools", [])
    st.session_state["_sr_direct"] = True
    try:
        result = create_board_exam_paper(
            filename=name, questions_json=json.dumps(questions, ensure_ascii=False),
            full_marks=to_bn_num(len(questions)), **header,
        )
    finally:
        st.session_state["_sr_direct"] = False
    if not os.path.exists(name):
        return "", result
    parts = ", ".join(f"অধ্যায় {to_bn_num(i + 1)}: {to_bn_num(len(g))}টি" for i, g in enumerate(chosen))
    return name, f"মোট {to_bn_num(len(questions))}টি প্রশ্ন ({parts})"


def _sr_set_scope(scope: dict):
    st.session_state["sr_scope"] = scope
    # পুরোনো অধ্যায়ের পড়া টেক্সট সাফ, যাতে নতুন সীমায় ভুল অধ্যায় না মেশে
    st.session_state["last_read_chapter_text"] = ""
    st.session_state["_turn_chapters"] = {}
    st.session_state["last_read_chapter_label"] = scope.get("path", "")
    st.session_state["last_read_pages_range"] = None
    st.session_state["requested_chapter_target"] = scope.get("path", "")


# --- বাম পাশের সাইডবার ---
with st.sidebar:
    # আপলোড করা ফাইল থেকে অধ্যায় তালিকা আগেই প্রস্তুত রাখা
    active_docs = st.session_state.get("uploaded_docs_list", [])
    detected_pdf_chapters = []
    for d_item in active_docs:
        ch_list = d_item.get("chapters") or []
        if ch_list:
            detected_pdf_chapters = ch_list

    # ১. নতুন সেশন শুরু করুন
    if st.button("🔄 নতুন সেশন শুরু করুন", type="primary", use_container_width=True):
        st.session_state.messages = []
        st.session_state.uploaded_docs_list = []
        reset_keys = [
            "chat",
            "active_model_name",
            "latest_image",
            "latest_website",
            "latest_xlsx",
            "latest_docx",
            "pending_sidebar_prompt",
            "active_exam_papers",
            "active_excel_sheets",
            "last_read_chapter_text",
            "last_read_chapter_label",
            "last_read_pages_range",
            "requested_chapter_target",
            "sr_scope",
        ]
        for key in reset_keys:
            st.session_state.pop(key, None)
        st.rerun()

    # ২. বই লোড (Google Drive লিংক) ও ১-ক্লিক প্রশ্নপত্র তৈরি (একীভূত)
    with st.expander("📝 বই লোড ও ১-ক্লিক প্রশ্নপত্র", expanded=False):
        st.markdown("**🔗 ধাপ ১: Google Drive থেকে বই লোড**")
        saved_books = load_drive_books()
        if saved_books:
            book_names = list(saved_books.keys())
            sel_book = st.selectbox(
                "সংরক্ষিত বই বাছাই করুন",
                options=book_names,
                key="sb_drive_book_select",
            )
            c_load, c_del = st.columns([2, 1])
            if c_load.button("📥 লোড", type="primary", use_container_width=True, key="sb_drive_load_btn"):
                target_url = saved_books[sel_book]
                with st.spinner(f"ড্রাইভ থেকে '{sel_book}' ডাউনলোড ও ইনডেক্স হচ্ছে..."):
                    pdf_bytes, st_msg = _download_pdf_from_url(target_url)
                if pdf_bytes:
                    fname = sel_book if sel_book.lower().endswith(".pdf") else f"{sel_book}.pdf"
                    doc_entry = process_pdf_bytes(pdf_bytes, fname, st.session_state.client)
                    existing = [
                        d for d in st.session_state.uploaded_docs_list if d.get("name") != fname
                    ]
                    existing.append(doc_entry)
                    st.session_state.uploaded_docs_list = existing
                    st.success(f"✅ '{sel_book}' লোড হয়েছে ({doc_entry['mode']})")
                    st.rerun()
                else:
                    st.error(st_msg)
            if c_del.button("🗑️ মুছুন", use_container_width=True, key="sb_drive_del_btn"):
                saved_books.pop(sel_book, None)
                save_drive_books(saved_books)
                st.rerun()

        with st.form("gdrive_add_book_form"):
            gd_title = st.text_input(
                "বইয়ের নাম",
                value="",
                placeholder="যেমন: রসায়ন ৯ম-১০ম",
            )
            gd_url = st.text_input(
                "Google Drive শেয়ার লিংক",
                value="",
                placeholder="https://drive.google.com/file/d/.../view",
            )
            gd_save = st.checkbox("স্থায়ীভাবে সেভ রাখুন", value=True)
            gd_submit = st.form_submit_button(
                "🔗 লিংক থেকে লোড করুন",
                type="primary",
                use_container_width=True,
            )

        if gd_submit:
            clean_u = gd_url.strip()
            clean_t = gd_title.strip() or "Drive_Book"
            if not clean_u:
                st.warning("অনুগ্রহ করে Google Drive লিংক পেস্ট করুন।")
            else:
                with st.spinner(f"ড্রাইভ থেকে '{clean_t}' ডাউনলোড ও ইনডেক্স হচ্ছে..."):
                    pdf_bytes, st_msg = _download_pdf_from_url(clean_u)
                if pdf_bytes:
                    fname = clean_t if clean_t.lower().endswith(".pdf") else f"{clean_t}.pdf"
                    doc_entry = process_pdf_bytes(pdf_bytes, fname, st.session_state.client)
                    existing = [
                        d for d in st.session_state.uploaded_docs_list if d.get("name") != fname
                    ]
                    existing.append(doc_entry)
                    st.session_state.uploaded_docs_list = existing
                    if gd_save:
                        books_now = load_drive_books()
                        books_now[clean_t.removesuffix(".pdf").strip()] = clean_u
                        save_drive_books(books_now)
                    st.success(f"✅ '{clean_t}' লোড হয়েছে ({doc_entry['mode']})")
                    st.rerun()
                else:
                    st.error(st_msg)

        st.divider()
        st.markdown("**✨ ধাপ ২: ১-ক্লিক প্রশ্নপত্র তৈরি**")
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
                f" যেহেতু মোট প্রশ্ন সংখ্যা {q_total_int}টি (১৫-এর বেশি), তাই সার্ভার টাইমআউট (503) এড়াতে "
                f"প্রতি ব্যাচে ১৫টি করে প্রশ্ন তৈরি করবে (যেমন ২৫টি হলে ১৫ + ১০টি): প্রথম ব্যাচে append_mode=False এবং পরবর্তী ব্যাচগুলোতে "
                f"একই filename দিয়ে append_mode=True চালাবে যতক্ষণ না পুরো {q_total_int}টি প্রশ্ন সম্পন্ন হয়।"
                if q_total_int > 15
                else " একবারেই সবগুলো প্রশ্ন append_mode=False দিয়ে তৈরি করবে।"
            )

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
                f"৪. প্রশ্নের মধ্যে বহুপদী সমাপ্তিসূচক প্রশ্ন (i, ii, iii) **৩ থেকে ৫টি** (এর বেশি নয়) এবং **কমপক্ষে ২টি উদ্দীপকভিত্তিক প্রশ্ন** (stimulus_title ও stimulus_text/stimulus_table/diagram_type-সহ) রাখবে। "
                f"যদি নির্বাচিত অধ্যায়ে চিত্র/রেখাচিত্র/গ্রাফ থাকে, তবে **অবশ্যই কমপক্ষে ২টি এবং সর্বোচ্চ ৫টি প্রশ্নে** প্রিসেট `diagram_type` (যেমন heating_curve, cooling_curve, particle_states, bohr_atom, vt_graph, circuit_series, venn, arrow_mapping, demand_supply, ppc ইত্যাদি) ব্যবহার করবে; আর অধ্যায়ে কোনো চিত্র/রেখাচিত্র/গ্রাফ না থাকলে চিত্র দেওয়ার দরকার নেই।\n"
                f"৫. সব গাণিতিক সূত্র, ভগ্নাংশ ও চিহ্ন অবশ্যই '$ ... $'-এর ভেতরে নির্ভুল LaTeX-এ লিখবে "
                f"(যেমন $\\frac{{\\sqrt{{3}}}}{{4}}a^2$, $2\\pi r$, $6\\sqrt{{3}}$—কখনোই root3 বা pi লিখবে না)।\n"
                f"৫ক. গ্রাফ/চিত্রসহ গণনার প্রশ্ন অবশ্যই সমাধানযোগ্য হবে: প্রয়োজনীয় সব মান প্রশ্নে বা চিত্রের অক্ষে দেখাবে (vt_graph-এ `diagram_values` বা stimulus_diagram_code-এ মান লেবেল), অংশ বোঝাতে বিন্দু O, A, B, C চিহ্নিত করে 'BC অংশ' লিখবে, এবং লেখার আগে নিজে সমাধান করে দেখবে সঠিক উত্তর অপশনে আছে। বহুপদী প্রশ্নে প্রতিটি বিবৃতি আলাদা যাচাই করবে, কোনো দুটি অপশন একই রাখবে না এবং একই ঘটনা থেকে ২টির বেশি প্রশ্ন করবে না।\n"
                f"৬. ১ থেকে {q_bn} পর্যন্ত কোনো প্রশ্ন বাদ না দিয়ে ক্রমানুসারে সাজাবে, "
                f"নিচে OMR বৃত্ত সারি রাখবে এবং শেষ পৃষ্ঠায় উত্তরমালা দেবে।{batch_clause}{excel_clause}"
            )
            short_badge = (
                f"📝 ১-ক্লিক প্রশ্নপত্র ({col_bn} কলাম): **{final_school}** — "
                f"{target_part} ({q_bn}টি প্রশ্ন)"
            )
            # নতুন প্রশ্নপত্রের আগে পুরোনো অধ্যায়ের ক্যাশ পরিষ্কার করা (যাতে ভুল অধ্যায়ের প্রশ্ন না আসে)
            st.session_state.pop("sr_scope", None)  # ১-ক্লিক ফর্ম আলাদা অধ্যায় ব্যবহার করে; ব্যাংকের সীমা মুছে দেওয়া হলো
            st.session_state["last_read_chapter_text"] = ""
            st.session_state["_turn_chapters"] = {}
            st.session_state["last_read_chapter_label"] = target_part
            st.session_state["last_read_pages_range"] = None
            st.session_state["requested_chapter_target"] = target_part
            st.session_state["pending_sidebar_prompt"] = (
                auto_prompt,
                short_badge,
            )
            st.rerun()

    # ৩. StudyRoom প্রশ্নব্যাংক (API থেকে ব্যাংক › বিষয় › অধ্যায় › টপিক ড্রপডাউন)
    with st.expander("📚 StudyRoom প্রশ্নব্যাংক", expanded=False):
        _scope_now = st.session_state.get("sr_scope")
        if _scope_now:
            st.success(
                f"🎯 সক্রিয় সীমা: **{_scope_now.get('bank')}** › {_scope_now.get('path')}"
                + (f" (topic_id={_scope_now['topic_id']})" if _scope_now.get("topic_id") else "")
            )
            if st.button("✖ সীমা মুছুন", use_container_width=True, key="sr_clear_scope"):
                st.session_state.pop("sr_scope", None)
                st.rerun()

        if not get_secret("STUDYROOM_AGENT_TOKEN"):
            st.warning("Streamlit Secrets-এ `STUDYROOM_AGENT_TOKEN` যোগ করুন।")
        else:
            if st.session_state.get("sr_banks") is None:
                if st.button("🔌 ব্যাংকের তালিকা লোড করুন", use_container_width=True, key="sr_load_banks"):
                    with st.spinner("ব্যাংকের তালিকা আনা হচ্ছে..."):
                        _b, _e = _sr_get_banks()
                    if _e:
                        st.error(_e)
                    else:
                        st.rerun()
            else:
                _banks = st.session_state["sr_banks"]
                _bank_titles = [b.get("title") or b.get("slug") or str(b.get("id")) for b in _banks]
                if not _bank_titles:
                    st.info("কোনো ব্যাংক পাওয়া যায়নি।")
                else:
                    sr_bank = st.selectbox("প্রশ্নব্যাংক", options=_bank_titles, key="sr_bank_sel")
                    c_ld, c_rf = st.columns(2)
                    _have = sr_bank in st.session_state.get("sr_topics", {})
                    if c_ld.button("📂 টপিক আনুন" if not _have else "🔄 রিফ্রেশ", use_container_width=True, key="sr_load_topics"):
                        with st.spinner("টপিক তালিকা আনা হচ্ছে (বড় ব্যাংকে কয়েক সেকেন্ড লাগতে পারে)..."):
                            _t, _e = _sr_get_topics(sr_bank, refresh=_have)
                        if _e:
                            st.error(_e)
                        else:
                            st.rerun()
                    if _have:
                        _topics = st.session_state["sr_topics"][sr_bank]
                        _entries = [(_sr_split_path(t.get("path"), t.get("title")), t) for t in _topics]
                        _entries = [e for e in _entries if e[0]]
                        st.caption(f"মোট {to_bn_num(len(_entries))}টি টপিক")
                        if st.session_state.get("sr_topics_partial", {}).get(sr_bank):
                            st.warning("⚠️ সার্ভার সীমার (429) কারণে তালিকা অসম্পূর্ণ। কিছুক্ষণ পর 🔄 রিফ্রেশ চাপুন।")
                        if len(_topics) >= 20000:
                            st.warning("টপিক সংখ্যা সীমায় পৌঁছেছে; তালিকা অসম্পূর্ণ হতে পারে।")
                        with st.expander("🔧 API ফিল্ড (ডিবাগ)"):
                            if _topics:
                                st.json(_topics[0])

                        _ROOT_NAMES = {_sr_norm(n) for n in _SR_CUSTOM_ORDER[:5]}
                        _lvl0_all = list(dict.fromkeys(e[0][0] for e in _entries))
                        _lvl0_roots = [n for n in _lvl0_all if _sr_norm(n) in _ROOT_NAMES]
                        _only_roots = False
                        if len(_lvl0_roots) >= 3 and len(_lvl0_all) > len(_lvl0_roots):
                            _only_roots = st.checkbox("শুধু অ্যাডমিন প্যানেলের মূল বিষয় দেখান", value=True, key="sr_only_roots", help="API থেকে আসা অতিরিক্ত/অপ্রদর্শিত টপিক (যেমন ট্র্যাশ বা পরীক্ষামূলক) লুকানো থাকবে")
                        _lvl_names = ["বিষয়", "অধ্যায়", "টপিক", "উপ-টপিক", "উপ-উপ-টপিক"]
                        _prefix: list[str] = []
                        _level = 0
                        while _level < 8:
                            _first: dict = {}
                            _cands = [e for e in _entries if len(e[0]) > _level and e[0][:_level] == _prefix]
                            for _i, (_parts, _t) in enumerate(_cands):
                                _nm = _parts[_level]
                                _k = _sr_order_val(_t) if len(_parts) == _level + 1 else None
                                if _nm not in _first:
                                    _first[_nm] = [_k, _i]
                                elif _first[_nm][0] is None and _k is not None:
                                    _first[_nm][0] = _k
                            _opts = sorted(
                                _first,
                                key=lambda n: _sr_opt_key(n, _first[n]),
                            )
                            if _level == 0 and _only_roots:
                                _opts = [o for o in _opts if _sr_norm(o) in _ROOT_NAMES] or _opts
                            if not _opts:
                                break
                            _label = _lvl_names[_level] if _level < len(_lvl_names) else f"স্তর {to_bn_num(_level + 1)}"
                            _choice = st.selectbox(
                                _label,
                                options=["— বাছাই করুন —"] + _opts,
                                key=f"sr_lv{_level}_{abs(hash((sr_bank,) + tuple(_prefix)))}",
                            )
                            if _choice.startswith("—"):
                                break
                            _prefix.append(_choice)
                            _level += 1

                        if not _prefix:
                            st.info("উপরের ড্রপডাউন থেকে অন্তত বিষয় বাছুন।")
                        else:
                            _matched = [e for e in _entries if e[0][: len(_prefix)] == _prefix]
                            _exact = [t for parts, t in _matched if parts == _prefix]
                            _node = _exact[0] if _exact else None
                            _ids = [t.get("id") for _, t in _matched if t.get("id") is not None]
                            _path_str = " > ".join(_prefix)
                            _can_up = bool(_node and _node.get("can_upload"))
                            if _node:
                                st.caption(f"✔ নির্দিষ্ট টপিক: id={_node.get('id')} • আপলোড: {'যায়' if _can_up else 'যায় না'}")
                            else:
                                st.caption(f"এই স্তরের নিচে {to_bn_num(len(_ids))}টি টপিক আছে। আপলোডের জন্য আরও নিচের স্তরের টপিক বাছুন।")

                            # --- একাধিক অধ্যায়: ড্রপডাউনের ঠিক নিচে যোগ ও তালিকা ---
                            _multi = st.session_state.setdefault("sr_multi", [])
                            _cur_ids = [_node.get("id")] if _node else list(_ids[:15])
                            _already = any(_m["path"] == _path_str and _m["bank"] == sr_bank for _m in _multi)
                            _ma, _mb2 = st.columns(2)
                            if _ma.button("✔ যোগ করা আছে" if _already else "➕ যোগ করুন", use_container_width=True, key="sr_multi_add", disabled=(_already or not _cur_ids), help="এই অধ্যায়/টপিক একাধিক-অধ্যায়ের তালিকায় যোগ হবে"):
                                _multi.append({"bank": sr_bank, "path": _path_str, "ids": _cur_ids})
                                st.rerun()
                            _mb2.markdown("**📋 " + to_bn_num(len(_multi)) + "টি বাছাই**")
                            with st.expander("📋 বাছাই করা অধ্যায়ের তালিকা (" + to_bn_num(len(_multi)) + ")", expanded=bool(_multi)):
                                if not _multi:
                                    st.caption("এখনো কিছু যোগ করা হয়নি। ➕ যোগ করুন চাপুন।")
                                for _mi, _m in enumerate(list(_multi)):
                                    _mc1, _mc2 = st.columns([5, 1])
                                    _mc1.caption(to_bn_num(_mi + 1) + ". " + _m["path"])
                                    if _mc2.button("✖", key=f"sr_multi_rm_{_mi}"):
                                        _multi.pop(_mi)
                                        st.rerun()
                                if _multi and st.button("🗑️ তালিকা খালি করুন", use_container_width=True, key="sr_multi_clear"):
                                    st.session_state["sr_multi"] = []
                                    st.rerun()

                            sr_n = st.number_input("প্রশ্ন সংখ্যা", min_value=5, max_value=100, value=25, step=5, key="sr_n")
                            _sr_school = st.text_input("প্রতিষ্ঠানের নাম (প্রশ্নপত্রের জন্য)", value="", placeholder="যেমন: কুমিল্লা হাই স্কুল", key="sr_school")
                            _sr_subj = st.text_input("বিষয় ও অভীক্ষা (ফাঁকা থাকলে টপিকের নাম)", value="", placeholder="যেমন: পদার্থবিজ্ঞান • বহুনির্বাচনি অভীক্ষা", key="sr_subj")
                            _sr_c1, _sr_c2 = st.columns(2)
                            _sr_code = _sr_c1.text_input("বিষয় কোড", value="", placeholder="যেমন: ১০৩", key="sr_code")
                            _sr_dur = _sr_c2.text_input("সময়", value="", placeholder="যেমন: ৩০ মিনিট", key="sr_dur")
                            _sr_cols = st.selectbox("কলাম লেআউট", options=[2, 3, 1], index=0, format_func=lambda c: f"{to_bn_num(c)} কলাম", key="sr_cols")
                            _id_use = [_node.get("id")] if _node else _ids[:15]
                            _ids_txt = ", ".join(str(x) for x in _id_use)
                            _fetch_hint = (
                                f"fetch_studyroom_data(resource='questions', topic_id=<id>, limit=50) "
                                f"— topic_id: {_ids_txt} (প্রতিটির জন্য আলাদা কল; ৫০-এর বেশি হলে page=2, ৩...)"
                            )
                            _scope = {
                                "bank": sr_bank,
                                "path": _path_str,
                                "topic_id": _node.get("id") if (_node and _can_up) else None,
                                "topic_ids": _ids[:60],
                                "can_upload": _can_up,
                            }
                            q_n = int(sr_n)
                            q_bn = to_bn_num(q_n)

                            if st.button("👀 ব্যাংকের সংরক্ষিত প্রশ্ন দেখান", use_container_width=True, key="sr_btn_view"):
                                _sr_set_scope(_scope)
                                st.session_state["pending_sidebar_prompt"] = (
                                    f"শুধুমাত্র StudyRoom প্রশ্নব্যাংক থেকে কাজ করো। ব্যাংক: '{sr_bank}', টপিক: '{_path_str}'। "
                                    f"{_fetch_hint} দিয়ে সর্বোচ্চ {q_n}টি সংরক্ষিত প্রশ্ন এনে সুন্দরভাবে দেখাও। "
                                    "ব্যাংকে যা আছে কেবল তা-ই দেখাবে; নিজে কোনো নতুন প্রশ্ন বানাবে না; কম থাকলে সংখ্যাটি জানাবে।",
                                    f"📚 ব্যাংকের প্রশ্ন দেখা: **{_path_str}** (সর্বোচ্চ {q_bn}টি)",
                                )
                                st.rerun()

                            if len(_multi) < 2 and st.button("✨ প্রশ্ন তৈরি করুন", type="primary", use_container_width=True, key="sr_btn_paper", help="এই অধ্যায়ের ব্যাংক-প্রশ্ন থেকে Word প্রশ্নপত্র তৈরি হবে"):
                                _sr_set_scope(_scope)
                                st.session_state["pending_sidebar_prompt"] = (
                                    f"শুধুমাত্র StudyRoom প্রশ্নব্যাংক থেকে কাজ করো। ব্যাংক: '{sr_bank}', টপিক: '{_path_str}'। "
                                    f"প্রথমে {_fetch_hint} দিয়ে {q_n}টি প্রশ্ন সংগ্রহ করো। এরপর **নিজে কোনো প্রশ্ন বানাবে বা বদলাবে না**—"
                                    "আনা প্রশ্নগুলো হুবহু (শুধু ফরম্যাট মিলিয়ে: options={'ক','খ','গ','ঘ'}, correct_option A→ক, B→খ, C→গ, D→ঘ, উদ্দীপক থাকলে stimulus_text-এ) "
                                    f"`create_board_exam_paper` টুলে দিয়ে Word (.docx) প্রশ্নপত্র বানাও (school_name='{_sr_school.strip() or 'StudyRoom'}', subject_name='{_sr_subj.strip() or _path_str}', subject_code='{_sr_code.strip() or '১১০'}', duration='{_sr_dur.strip() or q_bn + ' মিনিট'}', columns={int(_sr_cols)}, full_marks='{q_bn}')। "
                                    "ব্যাংকে প্রশ্ন কম থাকলে যতটি আছে ততটি দিয়েই বানিয়ে প্রকৃত সংখ্যা জানাবে; ঘাটতি পূরণে নিজে প্রশ্ন লিখবে না।",
                                    f"📚 ব্যাংক থেকে প্রশ্নপত্র: **{_path_str}** ({q_bn}টি)",
                                )
                                st.rerun()

                            if len(_multi) >= 2:
                                if st.button("✨ বাছাই করা অধ্যায়গুলো থেকে প্রশ্ন তৈরি করুন", type="primary", use_container_width=True, key="sr_multi_go"):
                                    with st.spinner("ব্যাংক থেকে প্রশ্নপত্র তৈরি হচ্ছে..."):
                                        st.session_state["sr_direct_result"] = _sr_build_multi_paper(_multi, q_n, {
                                            "school_name": _sr_school.strip() or "StudyRoom",
                                            "subject_name": _sr_subj.strip() or "একাধিক অধ্যায়",
                                            "subject_code": _sr_code.strip() or "১১০",
                                            "duration": _sr_dur.strip() or q_bn + " মিনিট",
                                            "columns": int(_sr_cols),
                                        })
                                _res = st.session_state.get("sr_direct_result")
                                if _res:
                                    _fname, _msg = _res
                                    if _fname and os.path.exists(_fname):
                                        st.success(_msg)
                                        with open(_fname, "rb") as _f:
                                            st.download_button("📥 প্রশ্নপত্র ডাউনলোড করুন", data=_f.read(), file_name=_fname,
                                                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                                               use_container_width=True, key="sr_direct_dl")
                                    else:
                                        st.error(_msg)
                            elif len(_multi) == 1:
                                st.caption("আরও অন্তত একটি অধ্যায় যোগ করলে একাধিক অধ্যায়ের বাটন আসবে।")


                            _book_note = (
                                "আপলোড করা বইয়ের একই অধ্যায়/টপিক read_pdf_chapter দিয়ে পড়ে তার ভিত্তিতে"
                                if st.session_state.get("uploaded_docs_list")
                                else "শুধু এই টপিকের পাঠ্যবিষয়ের ভিত্তিতে"
                            )
                            if st.button(
                                "⬆️ নতুন প্রশ্ন বানিয়ে ব্যাংকে আপলোড",
                                use_container_width=True,
                                disabled=not _can_up,
                                key="sr_btn_upload",
                                help="আপলোডের জন্য নির্দিষ্ট ও আপলোডযোগ্য (can_upload) টপিক বাছতে হবে",
                            ):
                                _sr_set_scope(_scope)
                                st.session_state["pending_sidebar_prompt"] = (
                                    f"StudyRoom ব্যাংক '{sr_bank}'-এর টপিক '{_path_str}' (topic_id={_node.get('id')})-এর জন্য {_book_note} "
                                    f"{q_n}টি নতুন বহুনির্বাচনি প্রশ্ন তৈরি করো। অন্য কোনো অধ্যায়/টপিকের বিষয় আনবে না। "
                                    f"প্রথমে fetch_studyroom_data(resource='questions', topic_id={_node.get('id')}) দিয়ে বিদ্যমান প্রশ্ন দেখে নাও যেন ডুপ্লিকেট না হয়। "
                                    f"তারপর `upload_to_studyroom`(bank_name='{sr_bank}', topic_id={_node.get('id')}, questions_json=...) চালাও "
                                    "(create_test_paper=false)। শেষে জানাও কয়টি যুক্ত হলো, কয়টি ডুপ্লিকেট বাদ গেল এবং অ্যাডমিন অনুমোদনের পর লাইভ হবে।",
                                    f"📚 নতুন প্রশ্ন আপলোড: **{_path_str}** ({q_bn}টি)",
                                )
                                st.rerun()

    # ৫. OMR মূল্যায়ন
    with st.expander("📊 OMR মূল্যায়ন", expanded=False):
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

    # ৬. হোয়াটসঅ্যাপ কন্টাক্টস
    with st.expander("📱 হোয়াটসঅ্যাপ কন্টাক্টস", expanded=False):
        saved_contacts = load_contacts()
        if saved_contacts:
            for cname, cphone in saved_contacts.items():
                st.write(f"• **{cname}**: `+{cphone}`")
        else:
            st.caption("এখনো কোনো নম্বর সেভ করা হয়নি।")

    # ৭. এজেন্টের স্থায়ী মেমোরি
    with st.expander("🧠 এজেন্টের স্থায়ী মেমোরি", expanded=False):
        for k, v in load_notes().items():
            st.markdown(f"**📌 {k}:** {v}")

    # ৮. ভয়েস রিডার সেটিংস
    with st.expander("🔊 ভয়েস রিডার সেটিংস", expanded=False):
        voice_choice = st.selectbox(
            "পড়ে শোনানোর কণ্ঠস্বর",
            options=["bn-BD-NabanitaNeural", "bn-BD-PradeepNeural"],
            format_func=lambda v: (
                "নারী কণ্ঠ (নবনিতা)" if "Nabanita" in v else "পুরুষ কণ্ঠ (প্রদীপ)"
            ),
        )
        st.session_state["selected_voice"] = voice_choice
        st.caption("টিপস: 'যা লেখা হয়েছে তা পড়' বললেই কেবল পড়ে শোনাবে।")

    # লোড করা বই/ফাইল থাকলে কেবল তখনই কমপ্যাক্ট ড্রপডাউনে দেখাবে
    if active_docs:
        with st.expander(f"📎 লোডকৃত বই ও ফাইল ({to_bn_num(len(active_docs))})", expanded=False):
            for d_item in active_docs:
                st.caption(f"✅ **{d_item['name']}** ({d_item['mode']})")
                ch_list = d_item.get("chapters") or []
                if ch_list:
                    for c in ch_list:
                        ct = f": {c['title']}" if c.get("title") else ""
                        st.caption(
                            f"• {c['label']}{ct} (পৃ. {c['start_page']}–{c['end_page']})"
                        )
            if st.button("🗑️ আপলোড তালিকা মুছুন", use_container_width=True):
                st.session_state.uploaded_docs_list = []
                st.rerun()

    latest_xlsx = st.session_state.get("latest_xlsx")
    if latest_xlsx and os.path.exists(latest_xlsx):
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

# --- মূল চ্যাট ইন্টারফেস ---
st.title("🤖 StudyRoom Agentic AI")
st.caption(
    "ভয়েস কমান্ড • ১-ক্লিক প্রশ্নপত্র (.docx) • অধ্যায়ভিত্তিক PDF রিডার • "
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
            render_email_cards(msg["emails"], f"hist_{idx}")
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
                "এখন বাম পাশের সাইডবারের **'📝 ১-ক্লিক প্রশ্নপত্র তৈরি'** ফরমে "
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
