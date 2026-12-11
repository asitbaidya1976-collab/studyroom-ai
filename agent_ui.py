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

# --- Gemini-স্টাইল পিল ইনপুট বারের কাস্টম CSS ---
st.markdown(
    """
    <style>
    /* নিচের পিন করা কন্টেইনারকে পরিচ্ছন্ন ও গোলাকার পিল বার বানানো */
    [data-testid="stBottom"] [data-testid="stHorizontalBlock"] {
        background-color: var(--secondary-background-color, #f8f9fa);
        border: 1px solid rgba(128, 128, 128, 0.28);
        border-radius: 32px;
        padding: 4px 12px;
        box-shadow: 0 2px 10px rgba(0, 0, 0, 0.06);
        align-items: center;
        gap: 4px;
    }

    /* মাঝখানের চ্যাট ইনপুটের আলাদা বর্ডার সরিয়ে একীভূত করা */
    [data-testid="stBottom"] [data-testid="stChatInput"] > div {
        border: none !important;
        box-shadow: none !important;
        background: transparent !important;
    }

    /* বাম পাশের '+' পপওভার বাটনকে বৃত্তাকার আইকনের রূপ দেওয়া */
    [data-testid="stBottom"] [data-testid="stPopover"] button {
        border: none !important;
        background: transparent !important;
        border-radius: 50% !important;
        padding: 6px 10px !important;
        font-size: 18px !important;
        box-shadow: none !important;
    }
    [data-testid="stBottom"] [data-testid="stPopover"] button:hover {
        background: rgba(128, 128, 128, 0.14) !important;
    }

    /* ডান পাশের অডিও ইনপুটের বাড়তি বক্স সরানো */
    [data-testid="stBottom"] [data-testid="stAudioInput"] > div {
        border: none !important;
        background: transparent !important;
        box-shadow: none !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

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
                        "এই স্ক্যান করা PDF ডকুমেন্টের সব লেখা, শিরোনাম, সংখ্যা ও টেবিলের তথ্য নির্ভুলভাবে টেক্সট আকারে বের করে দা