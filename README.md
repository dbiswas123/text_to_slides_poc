# Text ➜ Slides (PoC)

A tiny Streamlit app that turns a blurb into a clean, editable PowerPoint deck.

### Your choices baked in
- Neutral brand (charcoal titles), **Arial** for readability
- **Max 5 slides**, **4–5 bullets per slide**
- Slide titles derived from **subheads & keywords**
- **Text box input** only (paste your blurb)

### Quick start
```bash
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```
Open the local URL Streamlit prints, paste your text, hit **Generate slides**, then download the **.pptx**.

### Notes
- No external AI calls; purely heuristic (word frequency + sentence scoring).
- If your text uses headings (e.g., `# Intro`, `PROBLEM:`, or `1) Goal`), those inform slide titles.
- Edit freely in PPT, Keynote, or import to Google Slides.