# Skill: PPT Generation via python-pptx

## When to use

A user asks for a presentation, deck, slides, or .pptx file. Output is always a single `.pptx` file in the working directory.

## Workflow

### 1. Plan the deck

Before any code, decide:

- **Title** — short, specific. Not "AI Agents" but "Agent Reliability at 1M Users".
- **Audience** — engineers? execs? a board? This drives tone + density.
- **Slide count** — 8–12 for most asks, up to 20 for technical deep-dives.
- **Structure** — title / agenda / N×content / closing.
- **Palette** — pick a primary color and an accent. Stick with them.
- **One stat or quote per slide** if applicable — gives each slide a focal point.

State this plan in 2–3 sentences before writing the script, so the user can redirect.

### 2. Install dependencies

```bash
pip install --quiet --user python-pptx
# OR if pip isn't on PATH:
python3 -m pip install --quiet --user python-pptx
```

If the install fails (e.g. read-only filesystem), try without `--user`, then try a venv as a last resort.

### 3. Write the Python script

One file, `make_deck.py`, in the workdir. Use this template as a starting point — adapt the content, keep the structure:

```python
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dgm.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

# ── Brand palette ───────────────────────────────────────────────
PRIMARY   = RGBColor(0x1A, 0x1A, 0x2E)   # deep navy
ACCENT    = RGBColor(0xE9, 0x4F, 0x37)   # warm coral
LIGHT_BG  = RGBColor(0xF7, 0xF7, 0xF7)   # off-white
TEXT      = RGBColor(0x22, 0x22, 0x22)

FONT = "Calibri"

# ── Set up the presentation (16:9) ──────────────────────────────
prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]   # totally empty — we draw everything

def add_text(slide, text, *, left, top, width, height, size=18, bold=False, color=TEXT, align=PP_ALIGN.LEFT):
    """Place a text box with controlled font + color. Avoid placeholders."""
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box

def add_bullets(slide, items, *, left, top, width, height, size=18, color=TEXT):
    """Render a list of bullet strings as one text box."""
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        run = p.add_run()
        run.text = f"•  {item}"
        run.font.name = FONT
        run.font.size = Pt(size)
        run.font.color.rgb = color
        p.space_after = Pt(8)
    return box

def add_band(slide, color, *, left, top, width, height):
    """Solid color rectangle — used for headers, callouts, side bars."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape

def slide_title(prs, title, subtitle):
    s = prs.slides.add_slide(BLANK)
    add_band(s, PRIMARY, left=0, top=0, width=prs.slide_width, height=prs.slide_height)
    add_band(s, ACCENT, left=Inches(0.6), top=Inches(3.2), width=Inches(0.8), height=Inches(0.12))
    add_text(s, title,    left=Inches(0.6), top=Inches(2.4), width=Inches(12), height=Inches(1.2),
             size=44, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
    add_text(s, subtitle, left=Inches(0.6), top=Inches(3.6), width=Inches(12), height=Inches(0.8),
             size=20, color=RGBColor(0xCC, 0xCC, 0xCC))
    return s

def slide_content(prs, heading, bullets, *, callout=None):
    s = prs.slides.add_slide(BLANK)
    # Top band
    add_band(s, PRIMARY, left=0, top=0, width=prs.slide_width, height=Inches(0.6))
    add_text(s, heading, left=Inches(0.5), top=Inches(0.12), width=Inches(12.3), height=Inches(0.4),
             size=22, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
    # Bullets
    add_bullets(s, bullets, left=Inches(0.6), top=Inches(1.0), width=Inches(8.4), height=Inches(5.5),
                size=18)
    # Optional stat callout on the right
    if callout:
        stat, label = callout
        add_band(s, LIGHT_BG, left=Inches(9.2), top=Inches(1.0), width=Inches(3.7), height=Inches(3.5))
        add_text(s, stat,  left=Inches(9.2), top=Inches(1.4), width=Inches(3.7), height=Inches(1.6),
                 size=52, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
        add_text(s, label, left=Inches(9.2), top=Inches(3.1), width=Inches(3.7), height=Inches(1.2),
                 size=14, color=TEXT, align=PP_ALIGN.CENTER)
    return s

def slide_closing(prs, takeaway, cta=None):
    s = prs.slides.add_slide(BLANK)
    add_band(s, PRIMARY, left=0, top=0, width=prs.slide_width, height=prs.slide_height)
    add_text(s, takeaway, left=Inches(1), top=Inches(2.8), width=Inches(11.3), height=Inches(1.5),
             size=36, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), align=PP_ALIGN.CENTER)
    if cta:
        add_text(s, cta, left=Inches(1), top=Inches(4.2), width=Inches(11.3), height=Inches(0.8),
                 size=20, color=ACCENT, align=PP_ALIGN.CENTER)
    return s

# ── Build the deck ──────────────────────────────────────────────
slide_title(prs, "Deck Title Goes Here", "Audience or Date")

slide_content(prs, "Agenda", [
    "Section one — name it",
    "Section two — name it",
    "Section three — name it",
    "Section four — name it",
])

slide_content(prs, "Section One", [
    "First key point in ≤12 words",
    "Second key point in ≤12 words",
    "Third key point in ≤12 words",
], callout=("42%", "key stat that anchors this slide"))

# ... more content slides ...

slide_closing(prs, "One sentence that names the takeaway.", cta="What's the next step?")

# ── Save ────────────────────────────────────────────────────────
prs.save("filename-here.pptx")
print("Wrote filename-here.pptx with", len(prs.slides.__iter__()) if False else "N", "slides")
```

**IMPORTANT** — `from pptx.dgm.color import RGBColor` in the template above is **wrong**. The correct import is `from pptx.dml.color import RGBColor`. Use the correct one in your generated script.

### 4. Run the script

```bash
python3 make_deck.py
```

Capture stdout + stderr. If the script errors:
- `ModuleNotFoundError: pptx` → install step failed; retry with `python3 -m pip install --user python-pptx`.
- `AttributeError` on a python-pptx call → check the import paths (`pptx.util`, `pptx.dml.color`, `pptx.enum.*`).
- File permission errors → confirm `cwd` is writable; use `pwd` to check.

### 5. Verify

```bash
ls -la *.pptx
```

The file should exist and be > 20KB (anything smaller probably means an empty deck). Open it (mentally) to sanity-check the slide count matches what you planned.

### 6. Report

One short line: "Wrote `<filename>.pptx` — N slides covering <topic>."

## Common pitfalls

- **`pptx.util.Pt(0)` for font size** — silently produces 1-point text. Always use sizes ≥ 12.
- **Forgetting `tf.word_wrap = True`** — long bullets get cut off the right edge of the slide.
- **Adding text without setting `run.font.name`** — falls back to Calibri Light or Aptos which look inconsistent.
- **Using `slide.shapes.title.text = ...`** — only works on slide layouts that HAVE a title placeholder (0, 1, 2, 5). Layout 6 (BLANK) doesn't; use `add_textbox` instead.
- **Color tuples instead of `RGBColor`** — python-pptx wants the typed object, not `(26, 26, 46)`.

## Output template — final report

After saving:

```
Wrote `<filename>.pptx` — N slides.
Structure: title • agenda • <N-3> content • closing.
Palette: <primary hex> + <accent hex>.
```

Then stop. No filler.
