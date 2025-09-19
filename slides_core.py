import re
from collections import Counter
from typing import List, Dict, Tuple

try:
    from pptx import Presentation
    from pptx.util import Pt
    from pptx.dml.color import RGBColor
except Exception:
    Presentation = None  # Will raise if used without dependency

def normalize_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()

def split_sentences(text: str) -> List[str]:
    parts = re.split(r'(?<=[.!?])\s+|\n+', text)
    return [normalize_ws(p) for p in parts if normalize_ws(p)]

def detect_headings_lines(text: str) -> List[Tuple[str, bool]]:
    # Returns list of (line, is_heading)
    lines = [l.strip() for l in re.split(r"\n+", text) if l.strip()]
    out = []
    for ln in lines:
        is_head = False
        if ln.startswith("#"):
            is_head = True
        elif len(ln) <= 70 and (ln.isupper() or ln.endswith(":") or re.match(r"^\d+[\).]\s", ln)):
            is_head = True
        out.append((ln, is_head))
    return out

def extract_keywords(text: str, top_k=16) -> List[str]:
    stop = set(("""a an and the of for with into across at in on to from over under between by as is are was were be been being
                  this that those these it its it's we you i he she they them their our your not no yes or if but so than
                  can could should would may might will just really very more most much many few less least own same
                  do does did done doing have has had having about into onto via per each every any some such using use
                  me my mine ours yours theirs his her hers him herself himself themselves itself themselves""").split())
    words = re.findall(r"[A-Za-z][A-Za-z\-']+", text.lower())
    words = [w for w in words if w not in stop and len(w) > 2]
    counts = Counter(words)
    return [w for w,_ in counts.most_common(top_k)]

def score_sentence(sent: str, keywords: List[str]) -> float:
    words = re.findall(r"[A-Za-z][A-Za-z\-']+", sent.lower())
    if not words:
        return 0.0
    hit = sum(1 for w in words if w in set(keywords))
    L = len(words)
    bonus = 1.0 if 6 <= L <= 24 else 0.6 if 4 <= L <= 30 else 0.3
    return hit * bonus

def rank_sentences(text: str) -> List[str]:
    sents = split_sentences(text)
    kws = extract_keywords(text, top_k=18)
    scored = [(s, score_sentence(s, kws)) for s in sents]
    seen = set()
    ranked = []
    for s, sc in sorted(scored, key=lambda x: x[1], reverse=True):
        start = " ".join(s.lower().split()[:6])
        if start in seen:
            continue
        seen.add(start)
        ranked.append(s)
    return ranked

def title_from_text(text: str) -> str:
    sents = split_sentences(text)
    if not sents:
        return "Auto Slides"
    t = sents[0]
    words = t.split()
    if len(words) > 12:
        t = " ".join(words[:12])
    return t[:70]

def derive_titles_and_groups(text: str, ranked: List[str], max_slides: int, bullets_per_slide: int) -> List[Dict]:
    # Use headings to split sections; otherwise chunk top sentences evenly
    lines = detect_headings_lines(text)
    sections = []
    cur_title = None
    cur_body = []
    for ln, is_head in lines:
        if is_head:
            if cur_title or cur_body:
                sections.append((cur_title, "\n".join(cur_body)))
                cur_body = []
            cur_title = ln.lstrip("# ").rstrip(":").strip().title()
        else:
            cur_body.append(ln)
    if cur_title or cur_body:
        sections.append((cur_title, "\n".join(cur_body)))
    slides = []
    used = set()
    for title, body in sections:
        body_ranked = [s for s in ranked if s not in used and s in body]
        take = body_ranked[:bullets_per_slide]
        used.update(take)
        if take:
            slides.append({"title": title or "Key Points", "bullets": take})
        if len(slides) >= max_slides:
            break
    # If not enough slides, fill from remaining ranked sentences
    i = 0
    while len(slides) < max_slides and i < len(ranked):
        take = [s for s in ranked[i:i+bullets_per_slide] if s not in used]
        i += bullets_per_slide
        if not take:
            break
        # Make a simple keyword-based title
        kws = extract_keywords(" ".join(take), top_k=5)
        t = " ".join(w.capitalize() for w in kws[:3]) or "Key Points"
        slides.append({"title": t, "bullets": take})
    # Trim bullets to 4–5 for density
    for sl in slides:
        sl["bullets"] = sl["bullets"][:5]
        if len(sl["bullets"]) > 4 and len(slides) >= 2:
            pass
    return slides[:max_slides]

def summarize_to_slides(text: str, bullets_per_slide=5, max_slides=5, derive_titles=True):
    text = normalize_ws(text)
    ranked = rank_sentences(text)
    deck_title = title_from_text(text)
    if derive_titles:
        slides = derive_titles_and_groups(text, ranked, max_slides, bullets_per_slide)
    else:
        # Simple even chunking
        bullets = ranked[: bullets_per_slide * max_slides]
        slides = []
        for i in range(0, len(bullets), bullets_per_slide):
            grp = bullets[i:i+bullets_per_slide]
            if not grp:
                break
            slides.append({"title": f"Key Points {len(slides)+1}", "bullets": grp})
        slides = slides[:max_slides]
    if not slides:
        slides = [{"title": "Key Points", "bullets": ranked[:min(4, len(ranked))]}]
    return slides, deck_title

def build_pptx_from_text(text: str, out_path: str, slides: List[Dict], deck_title: str, bullets_per_slide=5, brand_hex="#111827"):
    if Presentation is None:
        raise RuntimeError("python-pptx is not installed. Please `pip install python-pptx`.")
    prs = Presentation()
    primary = RGBColor.from_string(brand_hex.replace("#","").upper())
    # Title
    title_layout = prs.slide_layouts[0]
    s0 = prs.slides.add_slide(title_layout)
    s0.shapes.title.text = deck_title
    s0.placeholders[1].text = "Auto-generated from your blurb"
    for shp in s0.shapes:
        if hasattr(shp, "text_frame") and shp.text_frame:
            for p in shp.text_frame.paragraphs:
                for r in p.runs:
                    r.font.name = "Arial"
                    r.font.size = Pt(36 if shp == s0.shapes.title else 20)
                    r.font.color.rgb = primary
    # Content
    content_layout = prs.slide_layouts[1]
    for sl in slides[:5]:  # cap 5 slides per your preference
        s = prs.slides.add_slide(content_layout)
        s.shapes.title.text = sl["title"]
        tf = s.placeholders[1].text_frame
        tf.clear()
        for j, b in enumerate(sl["bullets"][:5]):
            p = tf.add_paragraph() if j>0 else tf.paragraphs[0]
            p.text = b
            p.level = 0
        # styling
        s.shapes.title.text_frame.paragraphs[0].runs[0].font.name = "Arial"
        s.shapes.title.text_frame.paragraphs[0].runs[0].font.size = Pt(28)
        s.shapes.title.text_frame.paragraphs[0].runs[0].font.color.rgb = primary
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.name = "Arial"
                r.font.size = Pt(20)
    prs.save(out_path)