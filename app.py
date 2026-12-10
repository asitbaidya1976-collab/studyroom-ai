import streamlit as st
from google import genai
from google.genai import types
import time
from google.genai import errors

st.set_page_config(page_title="StudyRoom AI Tutor", page_icon="🎓")
st.title("🎓 StudyRoom AI Tutor")
st.caption("আপনার নিজস্ব পিডিএফ, নোট বা প্রশ্নের ছবি থেকে উত্তর দিতে সক্ষম এআই টিউটর")

try:
    api_key = st.secrets["GEMINI_API_KEY"]
except Exception:
    with open("key.txt", "r", encoding="utf-8") as f:
        api_key = f.read().strip()

studyroom_instruction = """
তুমি 'StudyRoom AI Tutor'। তুমি বাংলাদেশের শিক্ষার্থীদের জন্য একজন দক্ষ ও বন্ধুত্বপূর্ণ শিক্ষক।
সব প্রশ্নের উত্তর সহজ, নির্ভুল ও প্রাঞ্জল বাংলায় দেবে।
যদি শিক্ষার্থী কোনো পিডিএফ, নোট বা ছবি আপলোড করে, তবে মূলত সেই ডকুমেন্টের তথ্যের ওপর ভিত্তি করে নির্ভুল উত্তর ও ব্যাখ্যা দেবে। ডকুমেন্টে উত্তর না থাকলে তা স্পষ্ট করে বলে দেবে।
"""

def start_new_chat():
    st.session_state.client = genai.Client(api_key=api_key)
    st.session_state.chat = st.session_state.client.chats.create(
        model="gemini-3.5-flash-lite",
        config=types.GenerateContentConfig(
            system_instruction=studyroom_instruction
        )
    )
    st.session_state.messages = []
    st.session_state.file_sent = False

# বামপাশের সাইডবারে ফাইল আপলোড ও রিসেট অপশন
with st.sidebar:
    st.header("📚 স্টাডি ম্যাটেরিয়াল")
    uploaded_file = st.file_uploader(
        "পিডিএফ, টেক্সট বা প্রশ্নের ছবি দিন",
        type=["pdf", "txt", "png", "jpg", "jpeg"]
    )
    if st.button("🔄 নতুন চ্যাট শুরু করুন"):
        start_new_chat()
        st.rerun()

# নতুন ফাইল আপলোড করলে বা সরালে নতুন চ্যাট শুরু করা
file_name = uploaded_file.name if uploaded_file else None
if "chat" not in st.session_state or st.session_state.get("current_file") != file_name:
    start_new_chat()
    st.session_state.current_file = file_name

if uploaded_file:
    st.info(f"📄 যুক্ত করা ফাইল: **{uploaded_file.name}** — এখন এই ফাইলটি নিয়ে যেকোনো প্রশ্ন করুন।")

# আগের কথোপকথন স্ক্রিনে দেখানো
for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

# শিক্ষার্থীর প্রশ্ন নেওয়া ও উত্তর দেখানো
if prompt := st.chat_input("আপনার প্রশ্ন বাংলা বা ইংরেজিতে লিখুন..."):
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.markdown(prompt)

    response = None
    with st.chat_message("assistant"):
        with st.spinner("ডকুমেন্ট পড়ে উত্তর তৈরি হচ্ছে..."):
            if uploaded_file and not st.session_state.file_sent:
                file_part = types.Part.from_bytes(
                    data=uploaded_file.getvalue(),
                    mime_type=uploaded_file.type or "application/pdf"
                )
                payload = [file_part, prompt]
                sending_file = True
            else:
                payload = prompt
                sending_file = False

            for attempt in range(3):
                try:
                    response = st.session_state.chat.send_message(payload)
                    if sending_file:
                        st.session_state.file_sent = True
                    break
                except errors.ServerError:
                    if attempt < 2:
                        time.sleep(2)
                    else:
                        st.warning("⚠️ AI সার্ভার এখন কিছুটা ব্যস্ত আছে। অনুগ্রহ করে কয়েক সেকেন্ড পর আবার প্রশ্নটি পাঠান।")
                except Exception as e:
                    if "429" in str(e) or "RESOURCE_EXHAUSTED" in str(e):
                        st.warning("⚠️ এক মিনিটে অনেক বেশি প্রশ্ন পাঠানো হয়েছে। অনুগ্রহ করে ৩০ সেকেন্ড পর আবার চেষ্টা করুন।")
                    else:
                        st.error("⚠️ উত্তর তৈরি করতে সাময়িক সমস্যা হয়েছে। দয়া করে আবার চেষ্টা করুন।")
                    break

            if response:
                st.markdown(response.text)

    if response:
        st.session_state.messages.append({"role": "assistant", "content": response.text})