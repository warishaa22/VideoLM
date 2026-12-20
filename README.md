# VideoLM - NotebookLM style app for YouTube videos

Paste a YouTube link and get:
- Summary and key takeaways
- Audio overview (two hosts podcast style)
- Slide deck (downloadable as PowerPoint)
- Quiz with score
- Chat with the video

Built with Streamlit, Google Gemini (Google AI Studio API key), gTTS and python-pptx.

## Run locally
1. pip install -r requirements.txt
2. Create .streamlit/secrets.toml and add: GOOGLE_API_KEY = "your key"
3. streamlit run app.py
