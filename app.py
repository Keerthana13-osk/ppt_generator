"""
AI-Powered PowerPoint Slide Generator
Main Flask application - Python backend
"""
from __future__ import annotations

import re
import io
from flask import Flask, render_template, request, send_file, jsonify
from werkzeug.utils import secure_filename

# ── Document parsers ──────────────────────────────────────────────────────────
import PyPDF2
import pdfplumber
import docx

# ── Slide builder ─────────────────────────────────────────────────────────────
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE_TYPE

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB max upload
ALLOWED_EXTENSIONS = {"txt", "pdf", "docx", "doc"}

# ─────────────────────────────────────────────────────────────────────────────
# Helper utilities
# ─────────────────────────────────────────────────────────────────────────────

def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def extract_text_from_txt(file) -> str:
    return file.read().decode("utf-8", errors="ignore")


def extract_text_from_pdf(file) -> str:
    text = ""
    try:
        with pdfplumber.open(file) as pdf:
            for page in pdf.pages:
                page_text = page.extract_text()
                if page_text:
                    text += page_text + "\n"
    except Exception:
        try:
            file.seek(0)
            reader = PyPDF2.PdfReader(file)
            for page in reader.pages:
                text += (page.extract_text() or "") + "\n"
        except Exception as e:
            text = f"[Could not extract PDF text: {e}]"
    return text


def extract_text_from_docx(file) -> str:
    doc = docx.Document(file)
    return "\n".join(para.text for para in doc.paragraphs if para.text.strip())


def extract_text(file, filename: str) -> str:
    ext = filename.rsplit(".", 1)[1].lower()
    if ext == "txt":
        return extract_text_from_txt(file)
    elif ext == "pdf":
        return extract_text_from_pdf(file)
    elif ext in ("docx", "doc"):
        return extract_text_from_docx(file)
    return ""


# ─────────────────────────────────────────────────────────────────────────────
# Key-point / slide-content extractor
# ─────────────────────────────────────────────────────────────────────────────

def clean_text(text: str) -> str:
    """Remove extra whitespace, fix line endings."""
    text = re.sub(r"\r\n|\r", "\n", text)
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def split_into_sentences(text: str) -> list[str]:
    """Reliable sentence splitter – returns only sentences with real content."""
    # Split on sentence-ending punctuation followed by whitespace
    sentences = re.split(r"(?<=[.!?])\s+", text)
    result = []
    for s in sentences:
        s = s.strip()
        # Keep sentences that are at least 25 chars and not just numbers/symbols
        if len(s) >= 25 and re.search(r"[a-zA-Z]{3,}", s):
            result.append(s)
    return result


def extract_paragraphs(text: str) -> list[str]:
    """Return meaningful paragraphs from raw text."""
    paragraphs = [p.strip() for p in text.split("\n\n") if len(p.strip()) > 40]
    if len(paragraphs) < 3:
        # fall back: split on single newlines
        paragraphs = [p.strip() for p in text.split("\n") if len(p.strip()) > 40]
    return paragraphs


def extract_bullets_from_text(text: str, max_bullets: int = 200) -> list[str]:
    """
    Extract a flat list of concise bullet-point strings from raw text.
    Each bullet is a trimmed sentence capped at ~120 characters.
    """
    bullets = []

    # 1) Try explicit list items first (lines starting with -, *, •, numbers)
    list_pattern = re.compile(
        r"^\s*(?:[\-\*\u2022]|\d+[.)\-])\s+(.+)", re.MULTILINE
    )
    for m in list_pattern.finditer(text):
        item = m.group(1).strip()
        if len(item) >= 20:
            bullets.append(item[:130])

    # 2) Fall back to sentence splitting when too few list items found
    if len(bullets) < 10:
        bullets = []
        all_sentences = split_into_sentences(text)
        for s in all_sentences:
            # Shorten very long sentences to keep slides readable
            if len(s) > 130:
                s = s[:127] + "…"
            bullets.append(s)

    return bullets[:max_bullets]


def build_slides_content(topic: str, raw_text: str, max_slides: int = 30) -> list[dict]:
    """
    Transform raw text into a list of slide dicts:
        {title, body_paragraphs: [str], slide_type}
    slide_type: 'title' | 'content' | 'section' | 'closing'

    Each content slide contains BULLETS_PER_SLIDE bullet points.
    """
    BULLETS_PER_SLIDE = 6   # target bullet points per content slide
    MIN_BULLETS       = 5   # guarantee at least this many

    raw_text = clean_text(raw_text)
    paragraphs = extract_paragraphs(raw_text)
    all_bullets = extract_bullets_from_text(raw_text)

    slides = []

    # ── Slide 1: Title ────────────────────────────────────────────────────────
    slides.append({
        "title": topic,
        "body_paragraphs": [
            "An AI-generated presentation",
            "Prepared using intelligent key-point extraction",
        ],
        "slide_type": "title",
    })

    # ── Slide 2: Overview / Agenda ────────────────────────────────────────────
    overview_bullets = []
    for para in paragraphs[:8]:
        first_sentence = re.split(r"[.!?]", para)[0].strip()
        if first_sentence and len(first_sentence) >= 15:
            overview_bullets.append(first_sentence[:110])
    if not overview_bullets:
        overview_bullets = all_bullets[:6] if all_bullets else ["Key topics from the document"]

    slides.append({
        "title": "Overview",
        "body_paragraphs": overview_bullets[:7],
        "slide_type": "section",
    })

    # ── Content slides ────────────────────────────────────────────────────────
    content_limit = max_slides - 3   # reserve title + overview + closing

    # Pad bullets if we have very few (repeat with slight rephrasing context)
    if len(all_bullets) < MIN_BULLETS * content_limit:
        # Expand by also pulling sentences from each paragraph individually
        extra = split_into_sentences(raw_text)
        seen = set(all_bullets)
        for s in extra:
            trimmed = (s[:127] + "…") if len(s) > 130 else s
            if trimmed not in seen:
                all_bullets.append(trimmed)
                seen.add(trimmed)

    # Group bullets into slides of BULLETS_PER_SLIDE each
    grouped_slides: list[list[str]] = []
    for i in range(0, len(all_bullets), BULLETS_PER_SLIDE):
        chunk = all_bullets[i : i + BULLETS_PER_SLIDE]
        # Pad the last chunk to at least MIN_BULLETS if possible
        if len(chunk) < MIN_BULLETS and all_bullets:
            chunk = chunk + all_bullets[: MIN_BULLETS - len(chunk)]
        grouped_slides.append(chunk)
        if len(grouped_slides) >= content_limit:
            break

    # If document is very short and we got nothing, make at least one slide
    if not grouped_slides and all_bullets:
        grouped_slides.append(all_bullets[:BULLETS_PER_SLIDE])

    for idx, bullet_list in enumerate(grouped_slides):
        # Derive slide title from the first bullet
        first_bullet = bullet_list[0] if bullet_list else ""
        first_phrase = re.split(r"[.!?,;]", first_bullet)[0].strip()
        slide_title = (first_phrase[:58] + "…") if len(first_phrase) > 58 else first_phrase
        if not slide_title:
            slide_title = f"{topic} – Part {idx + 1}"

        slides.append({
            "title": slide_title,
            "body_paragraphs": bullet_list,   # list of bullet strings
            "slide_type": "content",
        })

    # ── Closing slide ─────────────────────────────────────────────────────────
    slides.append({
        "title": "Thank You",
        "body_paragraphs": [
            f"End of presentation on: {topic}",
            "Generated by AI Slide Generator",
        ],
        "slide_type": "closing",
    })

    return slides[:max_slides]


# ─────────────────────────────────────────────────────────────────────────────
# PowerPoint builder – theme system
# ─────────────────────────────────────────────────────────────────────────────

WHITE = RGBColor(0xFF, 0xFF, 0xFF)

# ── 4 built-in themes (2 Light, 2 Dark) ───────────────────────────────────────
THEMES: dict[str, dict] = {
    # 1. Ocean Night (Dark)
    "ocean_night": {
        "name":         "Ocean Night",
        "bg":           RGBColor(0x0D, 0x1B, 0x2A),
        "header_bg":    RGBColor(0x0A, 0x14, 0x22),
        "accent1":      RGBColor(0x1F, 0x6F, 0xEB),
        "accent2":      RGBColor(0x06, 0xD6, 0xA0),
        "text":         RGBColor(0xF0, 0xF4, 0xFF),
        "muted":        RGBColor(0xA8, 0xB8, 0xD8),
        "gold":         RGBColor(0xFF, 0xD1, 0x66),
        "row1":         RGBColor(0x12, 0x24, 0x3C),
        "row2":         RGBColor(0x0E, 0x1B, 0x2E),
        "circle_fill":  RGBColor(0x1A, 0x2E, 0x4A),
        "close_circle": RGBColor(0x04, 0x55, 0x4A),
    },
    # 2. Midnight Rose (Dark)
    "midnight_rose": {
        "name":         "Midnight Rose",
        "bg":           RGBColor(0x1A, 0x0A, 0x14),
        "header_bg":    RGBColor(0x10, 0x06, 0x0E),
        "accent1":      RGBColor(0xEC, 0x48, 0x99),
        "accent2":      RGBColor(0xF5, 0x9E, 0x0B),
        "text":         RGBColor(0xFF, 0xF0, 0xF8),
        "muted":        RGBColor(0xD8, 0xA8, 0xC8),
        "gold":         RGBColor(0xFF, 0xD1, 0x66),
        "row1":         RGBColor(0x2A, 0x10, 0x20),
        "row2":         RGBColor(0x22, 0x0C, 0x1A),
        "circle_fill":  RGBColor(0x38, 0x14, 0x28),
        "close_circle": RGBColor(0x45, 0x10, 0x30),
    },
    # 3. Arctic Light (Light)
    "arctic_light": {
        "name":         "Arctic Light",
        "bg":           RGBColor(0xF8, 0xFA, 0xFC),
        "header_bg":    RGBColor(0xF1, 0xF5, 0xF9),
        "accent1":      RGBColor(0x02, 0x84, 0xC7),
        "accent2":      RGBColor(0x05, 0x96, 0x69),
        "text":         RGBColor(0x0F, 0x17, 0x2A),
        "muted":        RGBColor(0x47, 0x55, 0x69),
        "gold":         RGBColor(0xD9, 0x77, 0x06),
        "row1":         RGBColor(0xF1, 0xF5, 0xF9),
        "row2":         RGBColor(0xE2, 0xE8, 0xF0),
        "circle_fill":  RGBColor(0xE2, 0xE8, 0xF0),
        "close_circle": RGBColor(0xBA, 0xE6, 0xFD),
    },
    # 4. Solar Breeze (Light)
    "solar_breeze": {
        "name":         "Solar Breeze",
        "bg":           RGBColor(0xFF, 0xFA, 0xF0),
        "header_bg":    RGBColor(0xFF, 0xF4, 0xE6),
        "accent1":      RGBColor(0xEA, 0x58, 0x0C),
        "accent2":      RGBColor(0xBE, 0x18, 0x5D),
        "text":         RGBColor(0x43, 0x14, 0x07),
        "muted":        RGBColor(0x9A, 0x34, 0x12),
        "gold":         RGBColor(0xB4, 0x53, 0x09),
        "row1":         RGBColor(0xFF, 0xEF, 0xD5),
        "row2":         RGBColor(0xFF, 0xE4, 0xC4),
        "circle_fill":  RGBColor(0xFF, 0xE4, 0xC4),
        "close_circle": RGBColor(0xFE, 0xCA, 0xCA),
    },
}

DEFAULT_THEME = "ocean_night"


def set_slide_background(slide, color: RGBColor):
    """Fill slide background with a solid colour."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


# MSO shape auto-type IDs (from pptx)
_RECT = 1   # rectangle
_OVAL = 9   # oval / circle


def add_rectangle(slide, left, top, width, height, fill_color: RGBColor, line_color=None):
    """Add a filled rectangle shape (used for design accents)."""
    shape = slide.shapes.add_shape(_RECT, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if line_color:
        shape.line.color.rgb = line_color
    else:
        shape.line.fill.background()
    return shape


def add_text_box(slide, text, left, top, width, height,
                 font_size=18, bold=False, color=WHITE,
                 align=PP_ALIGN.LEFT, italic=False, wrap=True):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    run.font.name = "Calibri"
    return txBox


def build_title_slide(prs: Presentation, slide_data: dict, theme: dict):
    slide_layout = prs.slide_layouts[6]  # blank
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background(slide, theme["bg"])

    W = prs.slide_width
    H = prs.slide_height

    # Full-width accent bar at top
    add_rectangle(slide, 0, 0, W, Inches(0.12), theme["accent1"])

    # Large decorative circle (right side)
    circle = slide.shapes.add_shape(_OVAL, W - Inches(4.5), H // 2 - Inches(2.5), Inches(5), Inches(5))
    circle.fill.solid()
    circle.fill.fore_color.rgb = theme["circle_fill"]
    circle.line.fill.background()

    # Secondary accent vertical bar (left side)
    add_rectangle(slide, Inches(0.5), Inches(2.2), Inches(0.07), Inches(2.8), theme["accent2"])

    # Main title
    add_text_box(
        slide, slide_data["title"],
        left=Inches(0.8), top=Inches(2.0),
        width=Inches(7.5), height=Inches(1.8),
        font_size=44, bold=True, color=theme["text"],
        align=PP_ALIGN.LEFT
    )

    # Subtitle lines
    for i, line in enumerate(slide_data["body_paragraphs"][:2]):
        add_text_box(
            slide, line,
            left=Inches(0.8), top=Inches(3.9 + i * 0.55),
            width=Inches(7), height=Inches(0.5),
            font_size=18, color=theme["muted"],
            align=PP_ALIGN.LEFT
        )

    # Bottom bar
    add_rectangle(slide, 0, H - Inches(0.12), W, Inches(0.12), theme["accent2"])


def build_section_slide(prs: Presentation, slide_data: dict, theme: dict):
    """Overview / agenda slide."""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background(slide, theme["bg"])

    W = prs.slide_width
    H = prs.slide_height

    # Left panel background
    add_rectangle(slide, 0, 0, Inches(3.2), H, theme["header_bg"])

    # Accent lines
    add_rectangle(slide, 0, 0, Inches(0.08), H, theme["accent1"])
    add_rectangle(slide, 0, H - Inches(0.08), W, Inches(0.08), theme["accent2"])

    # Section label on left panel
    add_text_box(
        slide, "OVERVIEW",
        left=Inches(0.2), top=Inches(0.3),
        width=Inches(2.8), height=Inches(0.5),
        font_size=11, bold=True, color=theme["accent2"],
        align=PP_ALIGN.LEFT
    )
    add_text_box(
        slide, slide_data["title"],
        left=Inches(0.2), top=Inches(0.85),
        width=Inches(2.8), height=Inches(3.0),
        font_size=26, bold=True, color=theme["text"],
        align=PP_ALIGN.LEFT
    )

    # Bullet points on right panel
    right_top = Inches(0.6)
    for i, point in enumerate(slide_data["body_paragraphs"][:8]):
        y = right_top + i * Inches(0.65)
        dot = slide.shapes.add_shape(_OVAL, Inches(3.4), y + Inches(0.15), Inches(0.12), Inches(0.12))
        dot.fill.solid()
        dot.fill.fore_color.rgb = theme["accent2"]
        dot.line.fill.background()

        add_text_box(
            slide, point[:120],
            left=Inches(3.65), top=y,
            width=Inches(6.0), height=Inches(0.55),
            font_size=15, color=theme["text"],
            align=PP_ALIGN.LEFT
        )


def build_content_slide(prs: Presentation, slide_data: dict, slide_num: int, theme: dict):
    """Content slide rendered as a bullet-point list (5-7 points per slide)."""
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background(slide, theme["bg"])

    W = prs.slide_width
    H = prs.slide_height

    # ── Header band ───────────────────────────────────────────────────────────
    add_rectangle(slide, 0, 0, W, Inches(1.1), theme["header_bg"])
    add_rectangle(slide, 0, 0, Inches(0.5), Inches(1.1), theme["accent1"])  # left accent

    # Slide number badge
    add_text_box(
        slide, str(slide_num),
        left=W - Inches(1.0), top=Inches(0.28),
        width=Inches(0.7), height=Inches(0.45),
        font_size=12, bold=True, color=theme["accent2"],
        align=PP_ALIGN.CENTER
    )

    # Slide title
    add_text_box(
        slide, slide_data["title"],
        left=Inches(0.65), top=Inches(0.16),
        width=Inches(8.8), height=Inches(0.76),
        font_size=22, bold=True, color=theme["text"],
        align=PP_ALIGN.LEFT
    )

    # Underline accent
    add_rectangle(slide, Inches(0.65), Inches(1.02), Inches(8.5), Inches(0.04), theme["accent2"])

    # ── Bullet points ─────────────────────────────────────────────────────────
    bullets     = slide_data.get("body_paragraphs", [])
    num_bullets = len(bullets)
    if num_bullets == 0:
        return

    body_top      = Inches(1.22)
    footer_height = Inches(0.38)
    usable_h      = H - body_top - footer_height

    row_h     = min(usable_h / num_bullets, Inches(0.82))
    font_size = 14 if num_bullets <= 6 else 12

    for i, bullet_text in enumerate(bullets):
        y = body_top + i * row_h

        # Alternating row background
        add_rectangle(
            slide,
            left=Inches(0.35), top=y + Inches(0.04),
            width=W - Inches(0.7), height=row_h - Inches(0.08),
            fill_color=theme["row1"] if i % 2 == 0 else theme["row2"]
        )

        # Bullet dot
        dot_size = Inches(0.12)
        dot_x    = Inches(0.55)
        dot_y    = y + (row_h - dot_size) / 2
        dot = slide.shapes.add_shape(_OVAL, dot_x, dot_y, dot_size, dot_size)
        dot.fill.solid()
        dot.fill.fore_color.rgb = theme["accent2"]
        dot.line.fill.background()

        # Bullet text
        add_text_box(
            slide, bullet_text,
            left=Inches(0.82), top=y + Inches(0.05),
            width=W - Inches(1.2), height=row_h - Inches(0.1),
            font_size=font_size, color=theme["text"],
            align=PP_ALIGN.LEFT
        )

    # ── Footer ────────────────────────────────────────────────────────────────
    add_rectangle(slide, 0, H - footer_height, W, footer_height, theme["header_bg"])
    add_rectangle(slide, 0, H - Inches(0.05), W, Inches(0.05), theme["accent1"])


def build_closing_slide(prs: Presentation, slide_data: dict, theme: dict):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    set_slide_background(slide, theme["bg"])

    W = prs.slide_width
    H = prs.slide_height

    # Large decorative circle
    circle = slide.shapes.add_shape(_OVAL, W // 2 - Inches(2.5), H // 2 - Inches(2.5), Inches(5), Inches(5))
    circle.fill.solid()
    circle.fill.fore_color.rgb = theme["close_circle"]
    circle.line.fill.background()

    # Top + bottom bars
    add_rectangle(slide, 0, 0, W, Inches(0.1), theme["accent2"])
    add_rectangle(slide, 0, H - Inches(0.1), W, Inches(0.1), theme["accent1"])

    # "Thank You" text
    add_text_box(
        slide, slide_data["title"],
        left=Inches(1.0), top=Inches(2.2),
        width=Inches(8.0), height=Inches(1.5),
        font_size=52, bold=True, color=theme["text"],
        align=PP_ALIGN.CENTER
    )

    # Sub-lines
    for i, line in enumerate(slide_data["body_paragraphs"][:2]):
        add_text_box(
            slide, line,
            left=Inches(1.0), top=Inches(3.85 + i * 0.52),
            width=Inches(8.0), height=Inches(0.45),
            font_size=16, color=theme["muted"],
            align=PP_ALIGN.CENTER
        )

    # Gold accent line centre
    add_rectangle(slide, W // 2 - Inches(2), Inches(4.0), Inches(4), Inches(0.04), theme["gold"])


def generate_pptx(topic: str, slides_content: list[dict], theme_key: str = DEFAULT_THEME) -> bytes:
    """Build the full Presentation and return as bytes."""
    theme = THEMES.get(theme_key, THEMES[DEFAULT_THEME])

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    content_slide_num = 0

    for slide_data in slides_content:
        stype = slide_data.get("slide_type", "content")
        if stype == "title":
            build_title_slide(prs, slide_data, theme)
        elif stype == "section":
            build_section_slide(prs, slide_data, theme)
        elif stype == "closing":
            build_closing_slide(prs, slide_data, theme)
        else:
            content_slide_num += 1
            build_content_slide(prs, slide_data, content_slide_num, theme)

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────────────────────────────────────
# Flask routes
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/generate", methods=["POST"])
def generate():
    topic      = request.form.get("topic", "Presentation").strip() or "Presentation"
    max_slides = int(request.form.get("max_slides", 30))
    max_slides = max(5, min(max_slides, 30))
    theme_key  = request.form.get("theme", DEFAULT_THEME)
    if theme_key not in THEMES:
        theme_key = DEFAULT_THEME

    files = request.files.getlist("files")
    if not files or all(f.filename == "" for f in files):
        return jsonify({"error": "No files uploaded."}), 400

    combined_text = ""
    for f in files:
        if f and allowed_file(f.filename):
            combined_text += extract_text(f, secure_filename(f.filename)) + "\n\n"

    if not combined_text.strip():
        return jsonify({"error": "Could not extract any text from the uploaded files."}), 400

    slides_content = build_slides_content(topic, combined_text, max_slides)
    pptx_bytes     = generate_pptx(topic, slides_content, theme_key)

    safe_topic = re.sub(r"[^\w\s-]", "", topic).strip().replace(" ", "_")[:50]
    filename   = f"{safe_topic}_{theme_key}_presentation.pptx"

    return send_file(
        io.BytesIO(pptx_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation",
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
