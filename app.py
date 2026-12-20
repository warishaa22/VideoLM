import re
import io
import json
import requests
import streamlit as st
from google import genai
from google.genai import types
from youtube_transcript_api import YouTubeTranscriptApi
from gtts import gTTS
from pptx import Presentation
from pptx.util import Pt

# ---------------- page setup ----------------
st.set_page_config(page_title="VideoLM", page_icon="📓", layout="wide")

# the app tries these models one by one until one works
MODELS = ["gemini-3.8-flash", "gemini-flash-latest", "gemini-2.5-flash"]

# a little css to make it look like NotebookLM (light, rounded cards)
st.markdown("""
<style>
.stApp { background-color: #f8f9fa; color: #1f1f1f; }
section[data-testid="stSidebar"] { background-color: #ffffff; border-right: 1px solid #e0e0e0; }
h1, h2, h3 { color: #1f1f1f; }
div[data-testid="stVerticalBlockBorderWrapper"] { border-radius: 16px; background-color: #ffffff; }
.stButton > button, .stDownloadButton > button {
    border-radius: 20px; border: 1px solid #c4c7c5; background-color: #ffffff; color: #1f1f1f;
}
.stButton > button:hover { border-color: #1a73e8; color: #1a73e8; }
.slide-title { font-size: 28px; font-weight: 600; color: #1a73e8; }
</style>
""", unsafe_allow_html=True)


# ---------------- api key ----------------
def get_api_key():
    try:
        return st.secrets["GOOGLE_API_KEY"]
    except Exception:
        return None


api_key = get_api_key()
if api_key is None:
    st.error("Google AI Studio API key not found. Add GOOGLE_API_KEY in Streamlit secrets.")
    st.stop()

client = genai.Client(api_key=api_key)


# ---------------- helper functions ----------------
def get_video_id(url):
    # works for youtube.com/watch?v=..., youtu.be/..., shorts and embed links
    pattern = r"(?:v=|youtu\.be/|shorts/|embed/)([A-Za-z0-9_-]{11})"
    match = re.search(pattern, url)
    if match:
        return match.group(1)
    return None


def get_title(url):
    try:
        r = requests.get("https://www.youtube.com/oembed",
                         params={"url": url, "format": "json"}, timeout=10)
        return r.json()["title"]
    except Exception:
        return "YouTube Video"


def get_transcript(video_id):
    langs = ["en", "hi", "ur"]
    try:
        # new version of the library
        api = YouTubeTranscriptApi()
        data = api.fetch(video_id, languages=langs)
        return " ".join(item.text for item in data)
    except Exception:
        pass
    try:
        # old version of the library
        data = YouTubeTranscriptApi.get_transcript(video_id, languages=langs)
        return " ".join(item["text"] for item in data)
    except Exception:
        return None


def ask_gemini(prompt, as_json=False):
    if as_json:
        config = types.GenerateContentConfig(response_mime_type="application/json")
    else:
        config = types.GenerateContentConfig()

    errors = []
    for model in MODELS:
        try:
            response = client.models.generate_content(model=model, contents=prompt, config=config)
            text = response.text
            if as_json:
                return json.loads(text)
            return text
        except Exception as e:
            errors.append(model + ": " + str(e)[:150])   # try the next model

    # if every model failed, show the real error on the screen
    st.error("Gemini error. All models failed:\n\n" + "\n\n".join(errors))
    st.stop()


def short_text():
    # keep the transcript to a safe length
    return st.session_state.transcript[:60000]


def make_audio(script):
    # two hosts, two different accents so they sound a bit different
    audio_bytes = b""
    for line in script:
        tld = "com" if line["speaker"] == "A" else "co.uk"
        tts = gTTS(text=line["text"], lang="en", tld=tld)
        buffer = io.BytesIO()
        tts.write_to_fp(buffer)
        audio_bytes += buffer.getvalue()
    return audio_bytes


def make_pptx(title, slides):
    prs = Presentation()
    first = prs.slides.add_slide(prs.slide_layouts[0])
    first.shapes.title.text = title
    first.placeholders[1].text = "Made with VideoLM"

    for s in slides:
        slide = prs.slides.add_slide(prs.slide_layouts[1])
        slide.shapes.title.text = s["title"]
        body = slide.placeholders[1].text_frame
        for i, point in enumerate(s["points"]):
            if i == 0:
                para = body.paragraphs[0]
            else:
                para = body.add_paragraph()
            para.text = point
            para.font.size = Pt(20)
        slide.notes_slide.notes_text_frame.text = s.get("notes", "")

    buffer = io.BytesIO()
    prs.save(buffer)
    return buffer.getvalue()


# ---------------- session state ----------------
defaults = {
    "transcript": None, "title": None, "url": None,
    "summary": None, "script": None, "audio": None,
    "slides": None, "slide_no": 0, "quiz": None,
    "quiz_done": False, "chat": [],
}
for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value


def reset_outputs():
    for key in ["summary", "script", "audio", "slides", "quiz"]:
        st.session_state[key] = None
    st.session_state.slide_no = 0
    st.session_state.quiz_done = False
    st.session_state.chat = []


# ---------------- sidebar (sources panel) ----------------
with st.sidebar:
    st.title("📓 VideoLM")
    st.caption("Turn any YouTube video into an audio overview, slides and a quiz.")
    st.subheader("Sources")

    url = st.text_input("Paste YouTube link")
    if st.button("Add source", use_container_width=True):
        video_id = get_video_id(url)
        if video_id is None:
            st.error("That does not look like a YouTube link.")
        else:
            with st.spinner("Reading the video..."):
                text = get_transcript(video_id)
            if text is None:
                st.warning("Could not get the transcript. Paste it manually below.")
            else:
                reset_outputs()
                st.session_state.transcript = text
                st.session_state.title = get_title(url)
                st.session_state.url = url
                st.success("Source added!")

    with st.expander("Or paste transcript manually"):
        manual = st.text_area("Transcript text", height=150)
        if st.button("Use this text"):
            if len(manual) > 200:
                reset_outputs()
                st.session_state.transcript = manual
                st.session_state.title = "Pasted transcript"
                st.session_state.url = None
                st.success("Source added!")
            else:
                st.warning("Please paste a longer text.")

    if st.session_state.transcript:
        st.divider()
        st.write("**Current source:**")
        st.write(st.session_state.title)
        st.caption(f"{len(st.session_state.transcript.split())} words")


# ---------------- main area ----------------
if st.session_state.transcript is None:
    st.title("Welcome to VideoLM 👋")
    st.write("Paste a YouTube link in the sidebar and click **Add source** to begin.")
    st.stop()

st.title(st.session_state.title)
if st.session_state.url:
    st.video(st.session_state.url)

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    ["📝 Summary", "🎧 Audio Overview", "📊 Slide Deck", "❓ Quiz", "💬 Chat"])

# ---------- Summary ----------
with tab1:
    if st.button("Generate summary"):
        with st.spinner("Thinking..."):
            prompt = ("Summarize this video transcript in a short paragraph. "
                      "Then give 5 key takeaways as bullet points and 5 important terms "
                      "with one-line meanings. Use simple language.\n\n" + short_text())
            st.session_state.summary = ask_gemini(prompt)
    if st.session_state.summary:
        with st.container(border=True):
            st.markdown(st.session_state.summary)
        st.download_button("Download summary", st.session_state.summary, "summary.txt")

# ---------- Audio overview ----------
with tab2:
    st.write("A short podcast-style chat between two hosts about the video.")
    if st.button("Generate audio overview"):
        with st.spinner("Writing the script..."):
            prompt = (
                "Write a friendly podcast conversation between two hosts, A and B, "
                "explaining the main ideas of this video. Use simple words. "
                "Make it 12 to 16 short lines in total. Return JSON like this: "
                '[{"speaker": "A", "text": "..."}, {"speaker": "B", "text": "..."}]\n\n'
                + short_text())
            st.session_state.script = ask_gemini(prompt, as_json=True)
        with st.spinner("Making the audio..."):
            st.session_state.audio = make_audio(st.session_state.script)

    if st.session_state.audio:
        st.audio(st.session_state.audio, format="audio/mp3")
        st.download_button("Download audio", st.session_state.audio, "overview.mp3")
        with st.expander("Show script"):
            for line in st.session_state.script:
                name = "Host A" if line["speaker"] == "A" else "Host B"
                st.markdown(f"**{name}:** {line['text']}")

# ---------- Slide deck ----------
with tab3:
    number = st.slider("Number of slides", 4, 12, 7)
    if st.button("Generate slide deck"):
        with st.spinner("Making slides..."):
            prompt = (
                f"Make a slide deck with {number} slides from this video transcript. "
                "Each slide needs a short title, 3 to 4 short bullet points and speaker notes. "
                "Return JSON like this: "
                '[{"title": "...", "points": ["...", "..."], "notes": "..."}]\n\n'
                + short_text())
            st.session_state.slides = ask_gemini(prompt, as_json=True)
            st.session_state.slide_no = 0

    slides = st.session_state.slides
    if slides:
        n = st.session_state.slide_no
        slide = slides[n]
        with st.container(border=True):
            st.markdown(f"<div class='slide-title'>{slide['title']}</div>",
                        unsafe_allow_html=True)
            for point in slide["points"]:
                st.markdown(f"- {point}")
            st.caption(f"Slide {n + 1} of {len(slides)}")

        col1, col2, col3 = st.columns([1, 1, 4])
        if col1.button("⬅ Prev") and n > 0:
            st.session_state.slide_no -= 1
            st.rerun()
        if col2.button("Next ➡") and n < len(slides) - 1:
            st.session_state.slide_no += 1
            st.rerun()

        with st.expander("Speaker notes"):
            st.write(slide.get("notes", ""))

        pptx_file = make_pptx(st.session_state.title, slides)
        st.download_button("Download as PowerPoint", pptx_file, "slides.pptx")

# ---------- Quiz ----------
with tab4:
    q_count = st.slider("Number of questions", 3, 10, 5)
    if st.button("Generate quiz"):
        with st.spinner("Making quiz..."):
            prompt = (
                f"Make {q_count} multiple choice questions from this transcript. "
                "Each question has 4 options, the index (0 to 3) of the correct option, "
                "and a short explanation. Return JSON like this: "
                '[{"question": "...", "options": ["a", "b", "c", "d"], '
                '"correct_index": 0, "explanation": "..."}]\n\n' + short_text())
            st.session_state.quiz = ask_gemini(prompt, as_json=True)
            st.session_state.quiz_done = False
            # clear old answers
            for k in list(st.session_state.keys()):
                if k.startswith("q_"):
                    del st.session_state[k]

    quiz = st.session_state.quiz
    if quiz:
        with st.form("quiz_form"):
            for i, q in enumerate(quiz):
                st.markdown(f"**Q{i + 1}. {q['question']}**")
                st.radio("Choose one", q["options"], index=None,
                         key=f"q_{i}", label_visibility="collapsed")
            submitted = st.form_submit_button("Submit answers")
        if submitted:
            st.session_state.quiz_done = True

        if st.session_state.quiz_done:
            score = 0
            for i, q in enumerate(quiz):
                correct = q["options"][q["correct_index"]]
                chosen = st.session_state.get(f"q_{i}")
                if chosen == correct:
                    score += 1
                    st.success(f"Q{i + 1}: Correct! {q['explanation']}")
                else:
                    st.error(f"Q{i + 1}: Wrong. Correct answer: {correct}. {q['explanation']}")
            st.subheader(f"Your score: {score} / {len(quiz)}")
            if score == len(quiz):
                st.balloons()

# ---------- Chat with the video ----------
with tab5:
    st.write("Ask anything about the video.")
    for msg in st.session_state.chat:
        with st.chat_message(msg["role"]):
            st.write(msg["text"])

    question = st.chat_input("Ask a question about this video")
    if question:
        st.session_state.chat.append({"role": "user", "text": question})
        prompt = ("Answer the question using only this video transcript. "
                  "If the answer is not in it, say so.\n\nTranscript:\n" + short_text()
                  + "\n\nQuestion: " + question)
        try:
            answer = ask_gemini(prompt)
        except Exception:
            answer = "Sorry, something went wrong. Please try again."
        st.session_state.chat.append({"role": "assistant", "text": answer})
        st.rerun()
