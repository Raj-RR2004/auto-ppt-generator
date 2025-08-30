# Auto PPT Generator – Streamlit App
# Author: RAJNEESH
# GitHub: https://github.com/Raj-RR2004
# Notes: This app turns long-form text/markdown into a formatted PowerPoint using an uploaded template.
# - No API keys are stored or logged.
# - Supports OpenAI, Anthropic, and Google Gemini via user-supplied keys.

import io
import json
import re
import requests
from typing import List, Dict, Any, Tuple, Optional

import streamlit as st
from pptx import Presentation
from pptx.util import Inches, Pt

APP_TITLE = "📊 Auto PPT Generator — Your Text, Your Style"

# -------------------------- UI --------------------------
st.set_page_config(page_title="Auto PPT Generator", page_icon="📊", layout="centered")
st.title(APP_TITLE)
st.caption("Paste text/markdown → choose tone → upload a PPT template → download a styled deck.")

with st.expander("How it works"):
    st.markdown("""
1) We call your selected LLM (OpenAI / Anthropic / Gemini) with your pasted text + guidance.
2) The LLM returns a structured JSON plan (slide titles & bullet points).
3) We create slides by **reusing the uploaded template's layouts, styles, and colors**.
4) If your template has pictures, we can **reuse** them — no AI image generation.
    """)

# Left panel – inputs
with st.sidebar:
    st.header("Controls")
    provider = st.selectbox("LLM Provider", ["OpenAI", "Anthropic", "Gemini"], index=0)
    api_key = st.text_input("LLM API Key", type="password", help="Your key isn't stored or logged.")
    model_name = st.text_input("Model name (optional)", value="", help="Leave blank to use a sensible default for the selected provider.")
    max_slides = st.slider("Max slides", min_value=3, max_value=40, value=12, step=1)
    add_notes = st.checkbox("Auto-generate speaker notes", value=False)
    style_mode = st.selectbox("Tone / Style", ["default", "professional", "investor pitch", "technical", "visual-heavy"])
    st.markdown("---")
    st.markdown("**Privacy:** All processing happens in-memory. This app does **not** store API keys or text.")

user_text = st.text_area("Paste your text or markdown", height=260, placeholder="## Paste your content here\n- It can be long\n- Markdown is okay\n\n")
guidance = st.text_input("One-line guidance (optional)", placeholder="e.g., 'turn into an investor pitch deck'")
uploaded_template = st.file_uploader("Upload a PowerPoint template (.pptx or .potx)", type=["pptx", "potx"])

generate = st.button("🚀 Generate Presentation")

# -------------------------- LLM ROUTER --------------------------

DEFAULT_MODELS = {
    "OpenAI": "gpt-4o-mini",
    "Anthropic": "claude-3-haiku-20240307",
    "Gemini": "gemini-1.5-flash-latest",
}

SYSTEM_INSTRUCTIONS = """You are a slide authoring assistant.
Given long-form text (possibly markdown) and optional guidance, return a JSON array specifying slides.
Each array item MUST be an object: {"title": string, "content": [string, ...]}.
Rules:
- <= {max_slides} slides
- Bullets: concise, plain text (no markdown), 1 line each
- Prefer 3–6 bullets per slide
- Avoid duplicating content across slides
- Title-casing for slide titles
- If notes requested, include optional "notes" string per slide
- Respond with ONLY valid JSON (no commentary)
"""

def call_openai(api_key: str, prompt: str, model: str) -> str:
    url = "https://api.openai.com/v1/chat/completions"
    headers = {"Authorization": f"Bearer {api_key}"}
    payload = {
        "model": model or DEFAULT_MODELS["OpenAI"],
        "messages": [
            {"role": "system", "content": SYSTEM_INSTRUCTIONS.format(max_slides=max_slides)},
            {"role": "user", "content": prompt},
        ],
        "temperature": 0.3,
    }
    r = requests.post(url, headers=headers, json=payload, timeout=60)
    r.raise_for_status()
    data = r.json()
    return data["choices"][0]["message"]["content"]

def call_anthropic(api_key: str, prompt: str, model: str) -> str:
    url = "https://api.anthropic.com/v1/messages"
    headers = {
        "x-api-key": api_key,
        "anthropic-version": "2023-06-01",
        "content-type": "application/json",
    }
    payload = {
        "model": model or DEFAULT_MODELS["Anthropic"],
        "max_tokens": 2000,
        "temperature": 0.3,
        "system": SYSTEM_INSTRUCTIONS.format(max_slides=max_slides),
        "messages": [{"role": "user", "content": prompt}],
    }
    r = requests.post(url, headers=headers, json=payload, timeout=60)
    r.raise_for_status()
    data = r.json()
    # Anthropic returns a list of "content" blocks; pick the first text block
    parts = data.get("content", [])
    text = ""
    for p in parts:
        if p.get("type") == "text":
            text += p.get("text", "")
    return text

def call_gemini(api_key: str, prompt: str, model: str) -> str:
    base = "https://generativelanguage.googleapis.com/v1beta/models"
    model_id = model or DEFAULT_MODELS["Gemini"]
    url = f"{base}/{model_id}:generateContent?key={api_key}"
    payload = {"contents": [{"parts": [{"text": SYSTEM_INSTRUCTIONS.format(max_slides=max_slides) + "\n\n" + prompt}]}]}
    r = requests.post(url, json=payload, timeout=60)
    r.raise_for_status()
    data = r.json()
    return data["candidates"][0]["content"]["parts"][0]["text"]

def call_llm(provider: str, api_key: str, prompt: str, model: str) -> str:
    if provider == "OpenAI":
        return call_openai(api_key, prompt, model)
    if provider == "Anthropic":
        return call_anthropic(api_key, prompt, model)
    if provider == "Gemini":
        return call_gemini(api_key, prompt, model)
    raise ValueError("Unsupported provider")

# -------------------------- JSON PARSING --------------------------

def extract_json_block(s: str) -> str:
    # Try fenced code block first
    m = re.search(r"```(?:json)?\s*(\{.*?\}|\[.*?\])\s*```", s, flags=re.S|re.I)
    if m:
        return m.group(1)
    # Try to find first '[' and last ']' as a fallback
    start = s.find("[")
    end = s.rfind("]")
    if start != -1 and end != -1 and end > start:
        return s[start:end+1]
    return s  # may already be pure JSON

def safe_parse_slides(s: str) -> List[Dict[str, Any]]:
    s = extract_json_block(s).strip()
    try:
        data = json.loads(s)
        if isinstance(data, dict):
            # wrap single slide dict
            data = [data]
        cleaned = []
        for item in data:
            title = str(item.get("title", "")).strip()[:200]
            content = [str(x).strip() for x in item.get("content", []) if str(x).strip()]
            notes = item.get("notes")
            if title and content:
                cleaned.append({"title": title, "content": content, "notes": notes})
        return cleaned
    except Exception:
        return []

def naive_chunk_to_slides(text: str, limit: int) -> List[Dict[str, Any]]:
    # Fallback if LLM fails: chunk by paragraphs
    paras = [p.strip() for p in re.split(r"\n\s*\n", text) if p.strip()]
    slides = []
    for i, p in enumerate(paras[:limit]):
        lines = [ln.strip("- *#").strip() for ln in p.splitlines() if ln.strip()]
        title = lines[0][:60] if lines else f"Slide {i+1}"
        bullets = [ln for ln in lines[1:6]]
        if not bullets:
            bullets = [p[:120] + ("..." if len(p) > 120 else "")]
        slides.append({"title": title, "content": bullets})
    return slides

# -------------------------- PPT TEMPLATE HELPERS --------------------------

def collect_template_images(prs: Presentation, max_imgs: int = 6) -> List[bytes]:
    blobs = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.shape_type == 13:  # MSO_SHAPE_TYPE.PICTURE
                try:
                    blobs.append(shape.image.blob)
                except Exception:
                    pass
            if len(blobs) >= max_imgs:
                return blobs
    return blobs

def pick_layout(prs: Presentation) -> Tuple[int, int]:
    title_idx = 0
    content_idx = 1
    # Heuristic: find a layout with two placeholders (title + body)
    for i, layout in enumerate(prs.slide_layouts):
        ph_types = [ph.placeholder_format.type for ph in layout.placeholders]
        if 1 in ph_types and 2 in ph_types:  # 1=TITLE, 2=BODY
            content_idx = i
            break
    # Find a title-only layout
    for i, layout in enumerate(prs.slide_layouts):
        ph_types = [ph.placeholder_format.type for ph in layout.placeholders]
        if ph_types == [1]:
            title_idx = i
            break
    return title_idx, content_idx

def add_bullets_to_placeholder(placeholder, bullets: List[str]):
    tf = placeholder.text_frame
    tf.clear()
    if bullets:
        tf.text = bullets[0]
        for b in bullets[1:]:
            p = tf.add_paragraph()
            p.text = b
            p.level = 0

def add_image_if_available(slide, img_blob: Optional[bytes]):
    if not img_blob:
        return
    # Try to insert into a picture placeholder if present
    for shp in slide.placeholders:
        if shp.placeholder_format.type == 18:  # PICTURE
            try:
                shp.insert_picture(io.BytesIO(img_blob))
                return
            except Exception:
                pass
    # Else, add a small image to the bottom-right
    try:
        slide.shapes.add_picture(io.BytesIO(img_blob), Inches(8), Inches(5), width=Inches(1.5))
    except Exception:
        pass

def build_presentation(template_stream, plan: List[Dict[str, Any]], reuse_images=True) -> io.BytesIO:
    # Load the template
    prs = Presentation(template_stream)

    # Pick a layout that has title + content
    title_idx, body_idx = pick_layout(prs)
    layout = prs.slide_layouts[body_idx]

    # Collect template images if allowed
    imgs = collect_template_images(prs) if reuse_images else []

    # Now create new slides AFTER the template’s existing ones
    for i, slide_def in enumerate(plan):
        slide = prs.slides.add_slide(layout)

        # Title
        if slide.shapes.title:
            slide.shapes.title.text = slide_def.get("title", f"Slide {i+1}")

        # Body placeholder
        body_placeholder = None
        for ph in slide.placeholders:
            if ph.placeholder_format.type == 2:  # BODY
                body_placeholder = ph
                break
        if body_placeholder:
            add_bullets_to_placeholder(body_placeholder, slide_def.get("content", []))

        # Notes
        if slide_def.get("notes"):
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = slide_def["notes"]

        # Image reuse
        if imgs:
            img_blob = imgs[i % len(imgs)]
            add_image_if_available(slide, img_blob)

    # Save to buffer
    bio = io.BytesIO()
    prs.save(bio)
    bio.seek(0)
    return bio


# -------------------------- GENERATION --------------------------

def make_prompt(text: str, guidance: str, style: str, want_notes: bool) -> str:
    style_line = f"Desired style/tone: {style}." if style and style != "default" else ""
    notes_line = "Also include a concise 'notes' field per slide for speaker notes." if want_notes else "Do not include speaker notes."
    return f"""
Convert the following text into a slide plan.
{style_line}
{notes_line}
Return ONLY JSON as specified. Respect the slide limit.
Guidance: {guidance}
---
{text}
""".strip()

if generate:
    if not uploaded_template:
        st.error("Please upload a .pptx/.potx template first.")
    elif not user_text.strip():
        st.error("Please paste some text or markdown.")
    elif not api_key.strip():
        st.error("Please enter your API key for the selected provider.")
    else:
        with st.spinner("Creating slide plan with LLM..."):
            try:
                prompt = make_prompt(user_text, guidance, style_mode, add_notes)
                raw = call_llm(provider, api_key.strip(), prompt, model_name.strip())
                plan = safe_parse_slides(raw)
                if not plan:
                    st.warning("LLM did not return valid JSON. Falling back to a basic chunker.")
                    plan = naive_chunk_to_slides(user_text, max_slides)
                if len(plan) > max_slides:
                    plan = plan[:max_slides]
            except Exception as e:
                st.error(f"LLM error: {e}. Falling back to basic chunker.")
                plan = naive_chunk_to_slides(user_text, max_slides)

        st.success(f"Generated {len(plan)} slides.")
        with st.expander("Preview slide plan"):
            for i, sdef in enumerate(plan, 1):
                st.markdown(f"**{i}. {sdef.get('title','(no title)')}**")
                for b in sdef.get("content", []):
                    st.write(f"- {b}")
                if sdef.get("notes"):
                    st.caption(f"Notes: {sdef['notes']}")

        with st.spinner("Applying template styles & building PPT..."):
            try:
                deck = build_presentation(uploaded_template, plan, reuse_images=True)
                st.success("Presentation built successfully!")
                st.download_button("⬇️ Download .pptx", deck, file_name="generated_presentation.pptx")
                st.download_button("⬇️ Download slide plan JSON", data=json.dumps(plan, indent=2).encode("utf-8"), file_name="slide_plan.json")
            except Exception as e:
                st.error(f"Failed to build presentation: {e}")
