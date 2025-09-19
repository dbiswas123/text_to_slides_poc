import streamlit as st
from slides_core import summarize_to_slides, build_pptx_from_text

st.set_page_config(page_title="Text ➜ Slides (PoC)", layout="centered")

st.title("Text ➜ Slides (PoC)")
st.caption("Paste a blurb. Get a clean, editable .pptx deck. Neutral brand, 5-slide cap, 4–5 bullets/slide.")

with st.form("input"):
    text = st.text_area("Your blurb", height=300, placeholder="Paste 2–6 paragraphs…")
    max_slides = 5
    bullets_per_slide = 5  # we will trim to 4–5 in renderer
    derive_titles = True   # based on subheads/keywords
    submitted = st.form_submit_button("Generate slides")

if submitted:
    if not text or len(text.strip()) < 10:
        st.error("Please paste at least a few sentences.")
        st.stop()
    slides, title = summarize_to_slides(text, bullets_per_slide=bullets_per_slide, max_slides=max_slides, derive_titles=derive_titles)
    st.success(f"Draft created: {len(slides)} slides")
    # Build PPTX
    from tempfile import NamedTemporaryFile
    tmp = NamedTemporaryFile(delete=False, suffix=".pptx")
    build_pptx_from_text(text, tmp.name, slides=slides, deck_title=title, bullets_per_slide=bullets_per_slide, brand_hex="#111827")
    with open(tmp.name, "rb") as f:
        st.download_button("⬇️ Download PPTX", f, file_name="auto_slides.pptx", mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
    # Show preview as simple outline
    st.subheader("Preview")
    for i, slide in enumerate(slides, 1):
        st.markdown(f"**Slide {i}: {slide['title']}**")
        for b in slide['bullets']:
            st.markdown(f"- {b}")