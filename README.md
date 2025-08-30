# Auto PPT Generator — Your Text, Your Style

**Author:** RAJNEESH  
**College Email:** 23f3002888@ds.study.iitm.ac  
**GitHub:** [Raj-RR2004](https://github.com/Raj-RR2004)

Create a publicly accessible web app that turns bulk text/markdown into a fully formatted **PowerPoint** matching an uploaded template's look & feel.  
No images are *generated* with AI — the app can **reuse** images already present in the template.

---

## ✨ Features
- Paste long text or markdown
- Optional one-line guidance (e.g., *investor pitch deck*)
- **Bring your own LLM key** (OpenAI / Anthropic / Gemini). Keys are not stored or logged.
- Upload a `.pptx`/`.potx` template; we reuse its layouts, colors, fonts, and pictures
- Download the generated `.pptx`
- *(Optional)* auto speaker notes

## 🧰 Tech Stack
- **Frontend:** Streamlit  
- **LLM Router:** REST (`requests`) for OpenAI, Anthropic, Google Gemini  
- **PPT:** `python-pptx`

## 🚀 Quickstart (Local)
```bash
git clone https://github.com/Raj-RR2004/auto-ppt-generator.git
cd auto-ppt-generator
pip install -r requirements.txt
streamlit run app.py
```
Open the local URL printed in your terminal.

## 🔑 API Keys
Choose provider in the sidebar and paste your key:
- **OpenAI:** https://platform.openai.com/  
- **Anthropic:** https://console.anthropic.com/  
- **Google AI Studio (Gemini):** https://aistudio.google.com/

> **Privacy:** Keys are held only in memory for your session; we do not persist or log them.

## 🛠️ How Input Maps to Slides
We prompt the LLM to **return JSON** describing slides (title + bullets [+ optional notes]).  
If the LLM fails or returns invalid JSON, a **fallback chunker** splits your text into an appropriate number of slides.  
When building the deck, we:
1. Start from your uploaded template to inherit themes, fonts, and colors.  
2. Pick common title/body layouts and fill placeholders with your slide plan.  
3. If the template contains pictures, we **recycle** them into generated slides (no AI images).

## 🌐 One‑Click Hosting (Streamlit Cloud)
1. Push this repo to GitHub (see steps below).
2. Go to https://share.streamlit.io/ and connect your GitHub.
3. Choose repo: `Raj-RR2004/auto-ppt-generator`, main branch, **app file** `app.py`.
4. Deploy. In the deployed app, supply your API key at runtime.

## 📦 Push to GitHub (first time)
```bash
mkdir auto-ppt-generator && cd auto-ppt-generator
# (Place these files here)
git init
git config user.name "RAJNEESH"
git config user.email "23f3002888@ds.study.iitm.ac"
git add .
git commit -m "Initial commit: Auto PPT Generator"
git branch -M main
git remote add origin https://github.com/Raj-RR2004/auto-ppt-generator.git
git push -u origin main
```

## ✅ Submission Checklist
- Public GitHub repo with code, MIT License, and this README
- Hosted demo link (Streamlit Cloud)
- Short write‑up (see `WRITEUP.md`)

## 🧪 Notes & Limits
- Reasonable upload sizes only (Streamlit defaults apply)
- Layout inference is best‑effort; we rely on your template’s placeholders
- We never generate images with AI; only reuse template pictures

---

### MIT License
See [LICENSE](./LICENSE).
