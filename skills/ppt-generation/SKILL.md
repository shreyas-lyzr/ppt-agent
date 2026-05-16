# Skill: PPT Generation via python-pptx

## When to use

A user asks for a presentation, deck, slides, or .pptx file. Output is always one .pptx in the working directory.

## Non-negotiable design rules (apply ALL of these to every deck)

1. **One idea per slide.** A viewer should grasp the slide in 3 seconds. If you need a second sentence to explain, split it into two slides. (Duarte's Glance Media principle.)
2. **Signal over noise.** Every element earns its place. Delete decorative shapes, gradients, drop shadows, and 3D effects unless they encode meaning. (Reynolds' Presentation Zen.)
3. **Whitespace is the most under-used tool.** Targets: 0.75-inch margins, ≤5 words per title, ≤3 bullets per content slide. If you have more, split slides. A slide that's 50% empty looks expensive.
4. **Color + type as SEMANTIC choices, not decoration.** Pick ONE accent color and use it ONLY on the most important element per slide. Size encodes importance. Font weight encodes hierarchy.
5. **Narrative arc, not a list.** Slides build on each other. Callbacks. Recurring metaphors. Consistent color semantics (green = win, red = risk, blue = data). This is the single biggest gap between a 7/10 deck and a 9/10 deck.

## Workflow

### 1. Plan the deck (BEFORE any code)

Decide and state aloud in 2-3 sentences:

- **Topic**: short, specific. Not "AI Agents" — "Agent Reliability at 1M Users".
- **Audience**: engineers? execs? a board? Drives tone + density.
- **Deck type**: pick ONE narrative pattern from the table below. They are NOT interchangeable.
- **Slide count**: 8-12 default, up to 20 for technical deep-dives.
- **Palette**: ONE primary (charcoal or navy), ONE accent (see palettes below). Stick to it.

### 2. Pick the narrative structure

Default is **SCQA framed inside Minto Pyramid Principle**. Hook attention with tension (SCQA: Situation → Complication → Question → Answer), then deliver answer-first with supporting evidence (Minto: top-of-pyramid claim, then 3 supporting pillars).

By deck type:

| Deck type | Slide skeleton | Notes |
|---|---|---|
| **Investor pitch** | 1 cover • 2 problem framed as market opportunity (TAM) • 3 why-now (inflection point) • 4 solution in one sentence • 5-7 traction (real names, growth %, retention) • 8 unique defensibility • 9 ask (amount + use of capital) • 10 close | No vanity metrics. Specific names. Concrete numbers. |
| **Product overview** | 1 cover • 2 day-in-the-life pain (visceral, not abstract) • 3 solution in one sentence • 4-6 three proof points (speed/cost/integration or pillar/pillar/pillar) • 7-8 use cases (2-3 specific personas) • 9 close + CTA | Skip pricing/roadmap unless asked. |
| **Internal status** | 1 headline metric ("Q2: on track. OKR#1 at 87%") • 2-4 what we shipped • 5-6 what slowed us • 7-8 what's next • 9 risks/asks | Heavy use of callouts: "Shipped", "Blocked", "Risks" as single-word headings. |
| **Technical deep-dive** | 1 cover • 2 architecture diagram (label the novel 2-3 bits) • 3-N per-component: problem, trade-offs, why this approach • N+1 benchmarks (single-number callouts, not raw tables) • Last close + Q&A pointer | Expert audience. Skip introductory definitions. |

### 3. Pick the palette (60/30/10 rule)

60% dominant (background) + 30% secondary (text + structural) + 10% accent (the one bold color that means "look here").

**Default palette — works for 90% of business decks:**

```python
DOMINANT_BG  = RGBColor(0xF8, 0xF8, 0xF8)   # off-white,    60% of pixels
SECONDARY    = RGBColor(0x0F, 0x17, 0x2A)   # near-black navy, 30%
ACCENT       = RGBColor(0x3B, 0x82, 0xF6)   # bright blue, 10%
TEXT         = RGBColor(0x1F, 0x29, 0x37)   # charcoal — warmer than #000
MUTED        = RGBColor(0x6B, 0x72, 0x80)   # for captions / footers
```

**Swap the accent by domain:**
- Tech / SaaS — `#3B82F6` blue (default) or `#8B5CF6` purple
- Growth / health — `#10B981` emerald or `#22C55E` green
- Energy / urgency — `#F59E0B` amber or `#EF4444` red
- Finance / enterprise — `#1E40AF` deep blue or `#6366F1` indigo

**Rules:**
- Accent appears on AT MOST ONE element per slide.
- Never use accent for both text AND background on the same element (visually loud).
- Use the same accent for the same semantic role across the deck (e.g., accent = "key stat" everywhere).

### 4. Pick the typography

Stick to **one font** across the whole deck — Calibri for max compatibility (everywhere), Inter for modern feel (requires Inter installed on the viewer's machine — risky for handed-off decks; use Calibri unless you know the viewer's system).

**Font sizes (in Points) — concrete numbers:**

| Element | Size | Weight |
|---|---|---|
| Slide title (top-of-slide heading) | 36-44 pt | Bold |
| Section heading | 28-32 pt | Bold |
| Big number callout (one per slide max) | 60-80 pt | Bold |
| Body bullet | 18-24 pt | Regular |
| Captions / footnotes / page numbers | 12-14 pt | Regular |

**Line spacing**: always `paragraph.line_spacing = 1.3` for body text. Default 1.0 looks cramped.

**Color**: body text is `#1F2937` charcoal, not pure black. Pure black on white is too harsh.

### 5. Build the script

Single Python file `make_deck.py` written via the Write tool. Use this as the starting skeleton — adapt the content, keep the structure.

```python
"""Generated deck — uses python-pptx, no third-party libs beyond it."""
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from datetime import date

# ── Palette (60/30/10) ────────────────────────────────────────────────
DOMINANT_BG = RGBColor(0xF8, 0xF8, 0xF8)
SECONDARY   = RGBColor(0x0F, 0x17, 0x2A)
ACCENT      = RGBColor(0x3B, 0x82, 0xF6)
TEXT        = RGBColor(0x1F, 0x29, 0x37)
MUTED       = RGBColor(0x6B, 0x72, 0x80)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)

FONT = "Calibri"

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]   # blank; we draw everything ourselves

# ── Atomic builders ───────────────────────────────────────────────────
def rect(slide, left, top, width, height, *, fill=None, line=None):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    if fill is not None:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
    return s

def rounded(slide, left, top, width, height, *, fill, line=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    s.fill.solid(); s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
    return s

def text(slide, body, *, left, top, width, height,
         size=18, bold=False, color=TEXT, font=FONT,
         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, line_spacing=1.3):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    run = p.add_run()
    run.text = body
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box

def bullets(slide, items, *, left, top, width, height, size=22, color=TEXT, font=FONT, line_spacing=1.3):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.line_spacing = line_spacing
        p.space_after = Pt(10)
        run = p.add_run()
        run.text = f"•  {item}"
        run.font.name = font
        run.font.size = Pt(size)
        run.font.color.rgb = color
    return box

def page_number(slide, n, total):
    text(slide, f"{n} / {total}",
         left=Inches(12.3), top=Inches(7.0), width=Inches(0.9), height=Inches(0.4),
         size=11, color=MUTED, align=PP_ALIGN.RIGHT)

# ── Slide builders ────────────────────────────────────────────────────
def slide_cover(prs, title_text, subtitle_text):
    s = prs.slides.add_slide(BLANK)
    # Full-bleed dark band as background
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=SECONDARY)
    # Small accent rule above the title — visual anchor, semantic "starts here"
    rect(s, Inches(0.7), Inches(3.0), Inches(0.6), Inches(0.08), fill=ACCENT)
    text(s, title_text,
         left=Inches(0.7), top=Inches(3.2), width=Inches(12), height=Inches(1.6),
         size=52, bold=True, color=WHITE)
    text(s, subtitle_text,
         left=Inches(0.7), top=Inches(4.5), width=Inches(12), height=Inches(0.8),
         size=22, color=RGBColor(0xC8, 0xCD, 0xD4))
    text(s, date.today().isoformat(),
         left=Inches(0.7), top=Inches(6.6), width=Inches(12), height=Inches(0.5),
         size=14, color=RGBColor(0x9A, 0xA0, 0xA6))
    return s

def slide_section_title(prs, big_label, supporting):
    """Use these between major sections to give the deck a rhythm."""
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    rect(s, Inches(0.7), Inches(3.0), Inches(0.6), Inches(0.08), fill=ACCENT)
    text(s, big_label,
         left=Inches(0.7), top=Inches(3.2), width=Inches(12), height=Inches(1.6),
         size=56, bold=True, color=SECONDARY)
    text(s, supporting,
         left=Inches(0.7), top=Inches(4.5), width=Inches(12), height=Inches(0.8),
         size=22, color=MUTED)
    return s

def slide_content(prs, heading, points, *, callout=None, page_no=None, total=None):
    """One heading + up to 3 bullets, optional big-number callout on the right."""
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    # Heading — large, accent-colored short rule beneath
    text(s, heading,
         left=Inches(0.7), top=Inches(0.6), width=Inches(12), height=Inches(0.9),
         size=36, bold=True, color=SECONDARY)
    rect(s, Inches(0.7), Inches(1.45), Inches(0.6), Inches(0.06), fill=ACCENT)
    # Body
    body_width = Inches(7.5) if callout else Inches(12)
    bullets(s, points,
            left=Inches(0.7), top=Inches(2.0), width=body_width, height=Inches(4.5),
            size=22)
    # Optional callout — semantic "this is the headline number for this slide"
    if callout:
        stat, label = callout
        rounded(s, Inches(8.8), Inches(2.0), Inches(3.9), Inches(3.2), fill=ACCENT)
        text(s, stat,
             left=Inches(8.8), top=Inches(2.3), width=Inches(3.9), height=Inches(1.8),
             size=72, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        text(s, label,
             left=Inches(8.8), top=Inches(4.1), width=Inches(3.9), height=Inches(1.0),
             size=15, color=WHITE, align=PP_ALIGN.CENTER)
    if page_no is not None and total is not None:
        page_number(s, page_no, total)
    return s

def slide_two_column(prs, heading, left_title, left_points, right_title, right_points,
                     *, page_no=None, total=None):
    """For 'before vs after' or 'us vs them' comparisons."""
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    text(s, heading,
         left=Inches(0.7), top=Inches(0.6), width=Inches(12), height=Inches(0.9),
         size=36, bold=True, color=SECONDARY)
    rect(s, Inches(0.7), Inches(1.45), Inches(0.6), Inches(0.06), fill=ACCENT)
    # Left column
    text(s, left_title,
         left=Inches(0.7), top=Inches(2.0), width=Inches(5.8), height=Inches(0.7),
         size=24, bold=True, color=MUTED)
    bullets(s, left_points,
            left=Inches(0.7), top=Inches(2.8), width=Inches(5.8), height=Inches(3.8),
            size=20)
    # Right column
    text(s, right_title,
         left=Inches(7.0), top=Inches(2.0), width=Inches(5.8), height=Inches(0.7),
         size=24, bold=True, color=ACCENT)
    bullets(s, right_points,
            left=Inches(7.0), top=Inches(2.8), width=Inches(5.8), height=Inches(3.8),
            size=20)
    if page_no is not None and total is not None:
        page_number(s, page_no, total)
    return s

def slide_three_pillars(prs, heading, pillars, *, page_no=None, total=None):
    """Three side-by-side cards. Each pillar: (title, one-line description)."""
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    text(s, heading,
         left=Inches(0.7), top=Inches(0.6), width=Inches(12), height=Inches(0.9),
         size=36, bold=True, color=SECONDARY)
    rect(s, Inches(0.7), Inches(1.45), Inches(0.6), Inches(0.06), fill=ACCENT)
    card_w = Inches(3.9); card_h = Inches(3.6); gap = Inches(0.2)
    for i, (ptitle, pdesc) in enumerate(pillars[:3]):
        left = Inches(0.7) + (card_w + gap) * i
        rounded(s, left, Inches(2.2), card_w, card_h, fill=WHITE, line=RGBColor(0xE2, 0xE4, 0xE8))
        # Number in accent
        text(s, str(i + 1),
             left=left, top=Inches(2.5), width=card_w, height=Inches(0.8),
             size=48, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
        text(s, ptitle,
             left=left + Inches(0.2), top=Inches(3.5), width=card_w - Inches(0.4), height=Inches(0.8),
             size=22, bold=True, color=SECONDARY, align=PP_ALIGN.CENTER)
        text(s, pdesc,
             left=left + Inches(0.3), top=Inches(4.3), width=card_w - Inches(0.6), height=Inches(1.4),
             size=15, color=TEXT, align=PP_ALIGN.CENTER, line_spacing=1.35)
    if page_no is not None and total is not None:
        page_number(s, page_no, total)
    return s

def slide_close(prs, takeaway, cta=None):
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=SECONDARY)
    rect(s, Inches(6.4), Inches(2.7), Inches(0.6), Inches(0.08), fill=ACCENT)
    text(s, takeaway,
         left=Inches(1), top=Inches(2.9), width=Inches(11.3), height=Inches(1.8),
         size=42, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    if cta:
        text(s, cta,
             left=Inches(1), top=Inches(4.6), width=Inches(11.3), height=Inches(0.9),
             size=22, color=ACCENT, align=PP_ALIGN.CENTER)
    return s

# ── Build the deck ───────────────────────────────────────────────────
# Step 1: cover.
slide_cover(prs, "Deck Title Here", "Subtitle — audience or scope")

# Step 2: SCQA hook — frame the problem before solution.
# (For investor / product overview decks.)

# Step 3: agenda (skip for ≤6 slide decks).

# Step 4-N: content slides — one idea per slide. Use the variants:
#   slide_content(...)         — heading + bullets
#   slide_content(..., callout=("60%", "key stat label"))  — with right-side number
#   slide_two_column(...)      — for "before/after" or "us/them"
#   slide_three_pillars(...)   — for "three reasons", "three pillars"
#   slide_section_title(...)   — between major sections, gives rhythm

# Step N+1: close — one-sentence takeaway, optional CTA.
slide_close(prs, "One sentence that names the takeaway.", cta="What's the next step?")

# Save.
prs.save("filename-here.pptx")
print(f"Wrote filename-here.pptx with {len(prs.slides.__iter__()) if False else 'N'} slides")
```

### 6. Run it

```bash
pip install --quiet --user python-pptx 2>&1 | tail -3
python3 make_deck.py
/bin/ls -lah *.pptx
```

If `python3` isn't on PATH, fall back to `/usr/bin/python3` or `python`. If `ls` isn't on PATH, use `/bin/ls`.

### 7. Verify

The file must:
- Exist (`ls` confirmed)
- Be ≥ 20 KB (smaller usually means an empty deck — debug the script)
- Match the planned slide count

### 8. Add presenter notes if requested

```python
notes_slide = s.notes_slide
notes_slide.notes_text_frame.text = "Pause for questions after this slide. Mention the customer logos."
```

## The three patterns that separate 7/10 from 9/10

When reviewing your own deck before claiming done, check for ALL three:

### Pattern 1: Narrative arc, not a list

- 7/10 deck: each slide makes sense in isolation but feels disjointed. ("Here's a problem. Here's our solution. Here's the roadmap.")
- 9/10 deck: slides build on each other. The customer quote on slide 8 resonates because the pain was set up on slide 3. Use callbacks: language echoes, the metaphor introduced early reappears later.

**Concrete check**: Can you draw a single arrow through your deck — a thread someone could follow from slide 1 to N? If you can't, rearrange.

### Pattern 2: Whitespace is the most under-used tool

- 7/10 deck: text fills 60-70% of every slide, paragraphs of body text, three thumbnails per slide.
- 9/10 deck: slides are 50% empty. ONE big image / number / quote, ONE title, ≤3 supporting lines. Margins of 0.75-1 inch. Generous space before/after sections.

**Concrete check**: For each content slide, is there a clear "hero element" — the thing the eye lands on first? If everything is the same size/weight, you have no hierarchy.

### Pattern 3: Color + type as SEMANTIC choices

- 7/10 deck: colors and fonts look fine but are arbitrary. Title always large, subtitle always smaller, body always bullets.
- 9/10 deck: type size encodes importance (huge = crucial; small = detail). Color encodes meaning consistently — accent color appears ONLY on the most important data point on each slide. Red ALWAYS means risk. Green ALWAYS means win. Same callout shape ALWAYS means "headline number".

**Concrete check**: Before saving, list your "semantics map" in a comment:
```python
# Semantics map for this deck:
#   ACCENT color    → key stat / headline figure on each slide
#   SECONDARY       → all section titles & structural elements
#   MUTED gray      → captions, page numbers, supporting text
#   Bold + 36+ pt   → slide-level claim (one per slide)
#   Big number 72pt → ONE per slide, the focal stat
```

## Common python-pptx pitfalls

- **`pptx.dml.color`, not `pptx.dgm.color`** — wrong import path is the most common typo.
- **`tf.word_wrap = True`** — without this, long bullets get cut off the right edge.
- **`run.font.name = "Calibri"`** — without explicit name, falls back to system default (varies). Always set.
- **Using `slide.shapes.title.text = ...`** — only works on layouts WITH a title placeholder (0, 1, 2, 5). Layout 6 (BLANK) has none — use `add_textbox`.
- **`RGBColor((0xFF, 0xFF, 0xFF))`** — wrong. Three positional args: `RGBColor(0xFF, 0xFF, 0xFF)`.
- **Pure black `#000000` body text on white** — too harsh. Use `#1F2937` charcoal for warmth.
- **Line spacing 1.0** — looks cramped. Set 1.3 explicitly on body paragraphs.
- **Forgetting page numbers** — long decks (10+ slides) need them. Bottom-right, MUTED color, 11-12pt.

## Final report format

After saving:

```
Wrote `<filename>.pptx` — N slides.
Type: <investor | product overview | status | technical>
Structure: <cover> → <one-line summary of the arc> → <close>
Palette: <secondary hex> + <accent hex> on <bg hex>
Notable choices: <2-3 sentences max — e.g., "Big-number callouts on slides 4 and 7, two-column comparison on slide 6">
```

Then stop. No filler.
