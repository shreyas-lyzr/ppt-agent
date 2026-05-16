# Skill: PPT Generation via python-pptx

## When to use

A user asks for a presentation, deck, slides, or .pptx file. Output is always one .pptx in the working directory.

## Non-negotiable design rules (apply ALL of these to every deck)

0. **VISUAL-FIRST. NEVER DEFAULT TO BULLETS.** Before writing a single bullet, ask: *Can this be a diagram, timeline, table, comparison, or quote?* 90% of "bullet points" are timelines, comparisons, or process flows wearing a bullet-point costume. The slide-type → component map below is a HARD requirement, not a suggestion. **Every content slide MUST have at least one non-text visual element** (a colored card, a number callout, a diagram, a comparison table, a chart). Text-only slides are a failure mode.
1. **One idea per slide.** A viewer should grasp the slide in 3 seconds. If you need a second sentence to explain, split it into two slides. (Duarte's Glance Media principle.)
2. **Signal over noise.** Every element earns its place. Delete decorative shapes, gradients, drop shadows, and 3D effects unless they encode meaning. (Reynolds' Presentation Zen.)
3. **Whitespace is the most under-used tool.** Targets: 0.75-inch margins, ≤5 words per title, ≤3 bullets per content slide IF YOU HAVE TO USE BULLETS. If you have more, split slides or convert to a diagram. A slide that's 50% empty looks expensive.
4. **Color + type as SEMANTIC choices, not decoration.** Pick ONE accent color and use it ONLY on the most important element per slide. Size encodes importance. Font weight encodes hierarchy.
5. **Narrative arc, not a list.** Slides build on each other. Callbacks. Recurring metaphors. Consistent color semantics (green = win, red = risk, blue = data). This is the single biggest gap between a 7/10 deck and a 9/10 deck.

## AI-generated tells to AVOID (these are the "anyone can spot it" giveaways)

- **NO accent-color rule lines under titles.** That tiny colored bar under "Today's Agenda" is the #1 AI-generated tell. Delete it from every slide builder. Visual hierarchy comes from font size + weight, not decorative underlines.
- **NO centered body text.** Titles can be centered. Body bullets / descriptions are LEFT-aligned. Centered body text is the #2 tell.
- **NO repeating layouts.** If three consecutive content slides have the same structure, you've failed. Vary: card grid → diagram → comparison → big number → quote → flow.
- **NO "This slide outlines..." or "In this section we'll..."** language. State the thing directly.
- **NO Lorem ipsum, "Your content here", "Sample text", "TBD".** Search for these in the final deck before claiming done.
- **NO gradient fills, drop shadows, 3D effects.** Solid fills only. Transparency is allowed.
- **NO more than 3 fonts** in a deck (1 is ideal; 2 max is heading-vs-body).

## Slide-type → component map (HARD requirement)

When the user asks for a deck containing any of these slide types, you MUST use the corresponding builder. Do NOT use `slide_content` (bullets) for these:

| If the slide is about… | Use this builder, NOT bullets |
|---|---|
| A **timeline / roadmap / migration plan / phases** | `slide_timeline()` — horizontal phase blocks with labels |
| A **comparison ("us vs them", "before vs after", "with vs without")** | `slide_comparison()` — two-column with ✓/✗ rows |
| An **architecture / system diagram / stack** | `slide_architecture()` — stacked colored layers OR boxes-with-arrows |
| A **process / workflow / steps in order** | `slide_process_flow()` — arrow chain |
| **3 reasons / 3 pillars / 3 benefits / 3 themes** | `slide_three_pillars()` — three side-by-side cards |
| A **single big claim / "why now"** | `slide_big_statement()` — one huge sentence, lots of whitespace |
| A **customer quote / testimonial** | `slide_quote()` — large quote, attribution below |
| A **KPI / single most-important stat** | `slide_big_number()` — one ENORMOUS number |
| **Ranked numeric data / metric comparison** | `slide_data_viz()` — horizontal bar chart drawn from shapes |
| **Section opener / brand moment / market opportunity** | `slide_hero()` — eyebrow + huge title + color block (editorial) |
| **Title / cover / closing** | `slide_cover()` / `slide_close()` |
| **Agenda / table of contents** | `slide_content()` with bullets is fine (this is the ONE exception) |

If the content doesn't fit any of these, ask yourself again: am I sure this slide is needed? If yes, then `slide_content()` is the fallback — but it must be the EXCEPTION, not the default.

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

### Curated palette library (pick ONE for the whole deck)

These are pre-tested combinations. Pick the one closest to the deck's domain. Don't invent your own — these are calibrated for contrast and feel.

```python
PALETTES = {
    # Modern Tech (default) — confident, technical, slightly cool
    "modern-tech":      {"primary": 0x0F172A, "secondary": 0x1F2937, "accent": 0x3B82F6, "light": 0xE2E8F0, "bg": 0xF8FAFC},
    # Premium Enterprise — looks like McKinsey/Goldman
    "enterprise-deep":  {"primary": 0x1E1B4B, "secondary": 0x312E81, "accent": 0xF59E0B, "light": 0xE0E7FF, "bg": 0xFAFAFA},
    # Health / Wellness / Bio — green, calm
    "health-fresh":     {"primary": 0x064E3B, "secondary": 0x065F46, "accent": 0x10B981, "light": 0xD1FAE5, "bg": 0xF0FDF4},
    # Finance / Trust — deep blue + gold
    "finance-trust":    {"primary": 0x0C2461, "secondary": 0x1E3A8A, "accent": 0xEAB308, "light": 0xDBEAFE, "bg": 0xF8FAFC},
    # Energy / Bold — coral on charcoal, for launches
    "energy-coral":     {"primary": 0x18181B, "secondary": 0x27272A, "accent": 0xF97316, "light": 0xFFEDD5, "bg": 0xFAFAFA},
    # Calm Premium — muted teal, hospitality/luxury
    "premium-teal":     {"primary": 0x134E4A, "secondary": 0x115E59, "accent": 0xCBD5E1, "light": 0xCCFBF1, "bg": 0xF8FAFC},
    # Consumer Bright — for B2C product, app launches
    "consumer-bright":  {"primary": 0x1E1B4B, "secondary": 0x3730A3, "accent": 0xEC4899, "light": 0xFCE7F3, "bg": 0xFDF2F8},
    # Mono Editorial — minimal, near-black + one accent
    "mono-editorial":   {"primary": 0x111827, "secondary": 0x374151, "accent": 0xDC2626, "light": 0xF3F4F6, "bg": 0xFFFFFF},
}

# At the top of the script, pick ONE:
P = PALETTES["modern-tech"]   # or whichever fits the brief
PRIMARY   = RGBColor(P["primary"]   >> 16 & 0xFF, P["primary"]   >> 8 & 0xFF, P["primary"]   & 0xFF)
SECONDARY = RGBColor(P["secondary"] >> 16 & 0xFF, P["secondary"] >> 8 & 0xFF, P["secondary"] & 0xFF)
ACCENT    = RGBColor(P["accent"]    >> 16 & 0xFF, P["accent"]    >> 8 & 0xFF, P["accent"]    & 0xFF)
LIGHT     = RGBColor(P["light"]     >> 16 & 0xFF, P["light"]     >> 8 & 0xFF, P["light"]     & 0xFF)
DOMINANT_BG = RGBColor(P["bg"] >> 16 & 0xFF, P["bg"] >> 8 & 0xFF, P["bg"] & 0xFF)
TEXT  = RGBColor(0x1F, 0x29, 0x37)
MUTED = RGBColor(0x6B, 0x72, 0x80)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
```

### Style axis (corner radius + spacing — pick ONE for the whole deck)

Coherent design comes from a single style choice applied uniformly. Pick one based on the brief:

| Style | Corner radius | Spacing | Use for |
|---|---|---|---|
| **Sharp & Compact** | 0 (RECTANGLE) | tight (Inches(0.4) gaps) | Corporate / financial / dense info decks |
| **Rounded** (default) | Inches(0.1) | medium (Inches(0.5) gaps) | Modern SaaS / B2B / technical product |
| **Soft** | Inches(0.2) | airy (Inches(0.7) gaps) | Consumer / friendly / health |
| **Pill & Airy** | Inches(0.4) | very airy (Inches(0.9) gaps) | Premium / luxury / editorial |

Whichever you pick, USE THE SAME shape function across all builders. Don't mix RECTANGLE on one slide and ROUNDED_RECTANGLE on another — looks like the agent forgot.

### Mandatory: page number badges on every slide except cover and close

Every middle slide MUST have a page badge in the bottom-right. Make it a small circle or pill — same shape used consistently — at position `(Inches(12.3), Inches(7.0))` with text `"N / TOTAL"` in MUTED 11pt. This is non-optional. Decks without page numbers look unfinished.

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
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=PRIMARY)
    # A bold offset block on the left edge anchors the eye — feels intentional,
    # not the "tiny accent rule" AI tell.
    rect(s, 0, Inches(2.6), Inches(0.4), Inches(3.5), fill=ACCENT)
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
    """Use these between major sections to give the deck a rhythm.
    Big number-style label on the left, supporting text on the right."""
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    # Bold left-edge color block — feels editorial, not "small accent rule".
    rect(s, 0, 0, Inches(4.0), prs.slide_height, fill=ACCENT)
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
    # (No decorative accent rule under the title — that's an AI-generated tell.
    #  Visual hierarchy comes from font size + weight, not underlines.)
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
    # (No decorative accent rule under the title — that's an AI-generated tell.
    #  Visual hierarchy comes from font size + weight, not underlines.)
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
    # (No decorative accent rule under the title — that's an AI-generated tell.
    #  Visual hierarchy comes from font size + weight, not underlines.)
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

def slide_timeline(prs, heading, phases, *, page_no=None, total=None):
    """Use for migration plans, roadmaps, "what we'll do over N weeks", etc.

    phases: list of (short_label, description) tuples, e.g.:
        [("Week 1", "Deploy in staging VPC"), ("Week 2-3", "Migrate pilot agents"), ...]
    Renders as a horizontal band of color-blocks with labels above/below. NEVER bullets.
    """
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    text(s, heading,
         left=Inches(0.7), top=Inches(0.6), width=Inches(12), height=Inches(0.9),
         size=36, bold=True, color=SECONDARY)
    # (No decorative accent rule under the title — that's an AI-generated tell.
    #  Visual hierarchy comes from font size + weight, not underlines.)

    n = len(phases)
    avail_w = Inches(11.9)
    block_w_emu = int(avail_w / n)
    gap_emu = Inches(0.15)
    cell_w = block_w_emu - gap_emu
    top = Inches(3.2)
    height = Inches(0.9)

    # Continuous track behind the blocks (subtle, sets the timeline metaphor)
    rect(s, Inches(0.7), top + Inches(0.4), avail_w, Inches(0.1),
         fill=RGBColor(0xE2, 0xE4, 0xE8))

    for i, (label, desc) in enumerate(phases):
        left = Inches(0.7) + (block_w_emu * i)
        # Phase number circle on the track
        circle = s.shapes.add_shape(MSO_SHAPE.OVAL,
                                    left + (cell_w // 2) - Inches(0.3),
                                    top + Inches(0.15), Inches(0.6), Inches(0.6))
        circle.fill.solid(); circle.fill.fore_color.rgb = ACCENT
        circle.line.fill.background()
        text(s, str(i + 1),
             left=left + (cell_w // 2) - Inches(0.3), top=top + Inches(0.2),
             width=Inches(0.6), height=Inches(0.5),
             size=22, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        # Label above
        text(s, label,
             left=left, top=top - Inches(0.7), width=cell_w, height=Inches(0.5),
             size=18, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
        # Description below
        text(s, desc,
             left=left, top=top + Inches(1.1), width=cell_w, height=Inches(2.0),
             size=14, color=TEXT, align=PP_ALIGN.CENTER, line_spacing=1.35)
    if page_no is not None and total is not None:
        page_number(s, page_no, total)
    return s


def slide_comparison(prs, heading, left_label, left_rows, right_label, right_rows,
                     *, page_no=None, total=None):
    """Side-by-side comparison with check/cross marks. Use for "us vs them", "before vs after".

    left_rows, right_rows: lists of strings. Same length recommended.
    Left column shown muted (the worse one). Right column shown in accent (the better one).
    """
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    text(s, heading,
         left=Inches(0.7), top=Inches(0.6), width=Inches(12), height=Inches(0.9),
         size=36, bold=True, color=SECONDARY)
    # (No decorative accent rule under the title — that's an AI-generated tell.
    #  Visual hierarchy comes from font size + weight, not underlines.)

    col_w = Inches(5.9)
    gap = Inches(0.3)
    top = Inches(2.2)

    # Left column header
    left_x = Inches(0.7)
    rounded(s, left_x, top, col_w, Inches(0.7), fill=MUTED)
    text(s, left_label, left=left_x, top=top + Inches(0.15), width=col_w, height=Inches(0.5),
         size=20, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    # Right column header
    right_x = left_x + col_w + gap
    rounded(s, right_x, top, col_w, Inches(0.7), fill=ACCENT)
    text(s, right_label, left=right_x, top=top + Inches(0.15), width=col_w, height=Inches(0.5),
         size=20, bold=True, color=WHITE, align=PP_ALIGN.CENTER)

    # Rows — cross on left, check on right
    row_top = top + Inches(1.0)
    row_h = Inches(0.65)
    for i, (l, r) in enumerate(zip(left_rows, right_rows)):
        y = row_top + (row_h * i)
        # Left row: cross + text
        text(s, "✗",
             left=left_x + Inches(0.15), top=y, width=Inches(0.5), height=row_h,
             size=22, bold=True, color=RGBColor(0xDC, 0x26, 0x26))
        text(s, l,
             left=left_x + Inches(0.7), top=y + Inches(0.05), width=col_w - Inches(0.8), height=row_h,
             size=16, color=TEXT, line_spacing=1.3)
        # Right row: check + text
        text(s, "✓",
             left=right_x + Inches(0.15), top=y, width=Inches(0.5), height=row_h,
             size=22, bold=True, color=RGBColor(0x16, 0x9C, 0x4F))
        text(s, r,
             left=right_x + Inches(0.7), top=y + Inches(0.05), width=col_w - Inches(0.8), height=row_h,
             size=16, color=TEXT, line_spacing=1.3)

    if page_no is not None and total is not None:
        page_number(s, page_no, total)
    return s


def slide_architecture(prs, heading, layers, *, page_no=None, total=None):
    """Stacked architecture diagram — each layer is a colored band with name + components.

    layers: list of (layer_name, [component1, component2, ...]) tuples, top-to-bottom.
    Example: [("Application", ["Web UI", "Mobile App"]), ("API", ["REST", "GraphQL"]),
              ("Data", ["Postgres", "Redis"])]
    Top layer = closest to user; bottom = infrastructure.
    """
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    text(s, heading,
         left=Inches(0.7), top=Inches(0.6), width=Inches(12), height=Inches(0.9),
         size=36, bold=True, color=SECONDARY)
    # (No decorative accent rule under the title — that's an AI-generated tell.
    #  Visual hierarchy comes from font size + weight, not underlines.)

    # Layer colors — top layer in accent, deeper layers in graduated secondary.
    palette = [ACCENT,
               RGBColor(0x1E, 0x40, 0xAF),
               RGBColor(0x33, 0x4B, 0x7C),
               SECONDARY,
               RGBColor(0x4B, 0x55, 0x63)]
    n = len(layers)
    top_y = Inches(2.2)
    layer_h = Inches(4.5) // max(n, 1)
    layer_w = Inches(11.9)
    left = Inches(0.7)

    for i, (layer_name, components) in enumerate(layers):
        color = palette[i] if i < len(palette) else SECONDARY
        y = top_y + (layer_h * i)
        rounded(s, left, y, layer_w, layer_h - Inches(0.1), fill=color)
        # Layer label on the left
        text(s, layer_name,
             left=left + Inches(0.3), top=y + Inches(0.1), width=Inches(2.8),
             height=layer_h - Inches(0.2),
             size=18, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
        # Components as chips on the right
        chip_left = left + Inches(3.4)
        chip_w = (layer_w - Inches(3.6)) // max(len(components), 1)
        for j, comp in enumerate(components):
            cx = chip_left + (chip_w * j) + Inches(0.05)
            cy = y + Inches(0.2)
            rounded(s, cx, cy, chip_w - Inches(0.1), layer_h - Inches(0.4),
                    fill=WHITE)
            text(s, comp,
                 left=cx, top=cy, width=chip_w - Inches(0.1), height=layer_h - Inches(0.4),
                 size=13, color=color, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE,
                 bold=True)
    if page_no is not None and total is not None:
        page_number(s, page_no, total)
    return s


def slide_process_flow(prs, heading, steps, *, page_no=None, total=None):
    """Horizontal arrow chain — steps in order. Use for workflow / pipeline / journey.

    steps: list of (step_name, one_line_desc) tuples. ≤5 steps for visual clarity.
    """
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    text(s, heading,
         left=Inches(0.7), top=Inches(0.6), width=Inches(12), height=Inches(0.9),
         size=36, bold=True, color=SECONDARY)
    # (No decorative accent rule under the title — that's an AI-generated tell.
    #  Visual hierarchy comes from font size + weight, not underlines.)

    n = len(steps)
    avail = Inches(11.9)
    box_w = (avail - Inches(0.6) * (n - 1)) // max(n, 1)
    top = Inches(3.0)
    box_h = Inches(2.2)

    for i, (name, desc) in enumerate(steps):
        left = Inches(0.7) + (box_w + Inches(0.6)) * i
        # Pentagon/arrow shape
        shape = s.shapes.add_shape(MSO_SHAPE.PENTAGON, left, top, box_w, box_h)
        shape.fill.solid(); shape.fill.fore_color.rgb = ACCENT if i == n - 1 else SECONDARY
        shape.line.fill.background()
        text(s, name,
             left=left + Inches(0.15), top=top + Inches(0.3), width=box_w - Inches(0.5), height=Inches(0.7),
             size=20, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        text(s, desc,
             left=left + Inches(0.15), top=top + Inches(1.1), width=box_w - Inches(0.5), height=Inches(1.0),
             size=13, color=WHITE, align=PP_ALIGN.CENTER, line_spacing=1.3)
    if page_no is not None and total is not None:
        page_number(s, page_no, total)
    return s


def slide_big_statement(prs, statement, *, attribution=None):
    """ONE huge sentence centered on lots of whitespace. Use for 'why now',
    a manifesto line, or a key thesis. Forces silence around an idea.

    A single bold word or short phrase inside the sentence can be highlighted
    in ACCENT — far more powerful than any decorative rule."""
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    text(s, statement,
         left=Inches(1.5), top=Inches(2.5), width=Inches(10.3), height=Inches(3.0),
         size=44, bold=True, color=PRIMARY, align=PP_ALIGN.CENTER, line_spacing=1.3)
    if attribution:
        text(s, f"— {attribution}",
             left=Inches(1.5), top=Inches(5.8), width=Inches(10.3), height=Inches(0.5),
             size=18, color=MUTED, align=PP_ALIGN.CENTER)
    return s


def slide_quote(prs, quote, who, role_company):
    """Customer quote slide. Big quote, attribution below. Use for testimonials."""
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=PRIMARY)
    # Big quote mark in accent — the visual anchor.
    text(s, "“",
         left=Inches(1.2), top=Inches(1.0), width=Inches(2), height=Inches(2),
         size=140, bold=True, color=ACCENT)
    text(s, quote,
         left=Inches(1.5), top=Inches(2.5), width=Inches(10.3), height=Inches(3),
         size=32, bold=False, color=WHITE, line_spacing=1.35)
    text(s, who,
         left=Inches(1.5), top=Inches(5.85), width=Inches(10), height=Inches(0.5),
         size=20, bold=True, color=WHITE)
    text(s, role_company,
         left=Inches(1.5), top=Inches(6.35), width=Inches(10), height=Inches(0.5),
         size=16, color=RGBColor(0xC0, 0xC4, 0xCC))
    return s


def slide_big_number(prs, number, label, context_line=None):
    """ONE enormous number filling the slide. Use for headline KPI / wow stat.
    Different from slide_content's callout — this is THE whole slide."""
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    text(s, number,
         left=Inches(0), top=Inches(1.5), width=prs.slide_width, height=Inches(3.5),
         size=240, bold=True, color=ACCENT, align=PP_ALIGN.CENTER, line_spacing=1.0)
    text(s, label,
         left=Inches(0), top=Inches(5.0), width=prs.slide_width, height=Inches(0.8),
         size=32, bold=True, color=SECONDARY, align=PP_ALIGN.CENTER)
    if context_line:
        text(s, context_line,
             left=Inches(0), top=Inches(5.8), width=prs.slide_width, height=Inches(0.6),
             size=18, color=MUTED, align=PP_ALIGN.CENTER)
    return s


def slide_data_viz(prs, heading, bars, *, y_label=None, page_no=None, total=None):
    """Horizontal bar chart drawn from rectangles. Use for ranked metrics / comparisons.
    No matplotlib — we draw the bars ourselves.

    bars: list of (label, value, max_value) tuples. value/max_value determines bar width.
    Example: [("Lyzr", 67, 100), ("LangChain", 38, 100), ("CrewAI", 41, 100)]
    """
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    text(s, heading,
         left=Inches(0.7), top=Inches(0.6), width=Inches(12), height=Inches(0.9),
         size=36, bold=True, color=PRIMARY)

    if y_label:
        text(s, y_label,
             left=Inches(0.7), top=Inches(1.7), width=Inches(12), height=Inches(0.5),
             size=14, color=MUTED)

    chart_left = Inches(0.7)
    label_w = Inches(2.8)
    chart_track_w = Inches(9.8)
    top_y = Inches(2.4)
    row_h = Inches(0.7)
    gap = Inches(0.2)
    n = len(bars)

    for i, (label, value, max_value) in enumerate(bars):
        y = top_y + (row_h + gap) * i
        # Row label
        text(s, label,
             left=chart_left, top=y + Inches(0.1), width=label_w, height=row_h,
             size=18, bold=True, color=PRIMARY)
        # Track (light background)
        rounded(s, chart_left + label_w, y, chart_track_w, row_h, fill=LIGHT)
        # Filled bar — accent for the winner (first row), MUTED for others
        bar_w = int(chart_track_w * (value / max(max_value, 1)))
        if bar_w > 0:
            bar_color = ACCENT if i == 0 else MUTED
            rounded(s, chart_left + label_w, y, bar_w, row_h, fill=bar_color)
            # Value at the right edge of the bar
            text(s, str(value),
                 left=chart_left + label_w + bar_w - Inches(0.9), top=y + Inches(0.15),
                 width=Inches(0.8), height=row_h,
                 size=18, bold=True, color=WHITE, align=PP_ALIGN.RIGHT)
    if page_no is not None and total is not None:
        page_number(s, page_no, total)
    return s


def slide_hero(prs, eyebrow, big_title, supporting_text, *, page_no=None, total=None):
    """Hero / image-showcase-style slide. Without real images, we use a bold
    color block on one half + big text on the other. Editorial feel.

    Use for: section openers when you want to slow down. NOT every slide.
    """
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=DOMINANT_BG)
    # Right half: bold color block (stand-in for hero image)
    rect(s, Inches(7.0), 0, prs.slide_width - Inches(7.0), prs.slide_height, fill=PRIMARY)
    # The "image" — a giant accent shape inside the color block.
    s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(8.5), Inches(2.2), Inches(3.5), Inches(3.5))\
        .fill.solid()
    s.shapes[-1].fill.fore_color.rgb = ACCENT
    s.shapes[-1].line.fill.background()
    # Left half: text
    text(s, eyebrow.upper(),
         left=Inches(0.7), top=Inches(2.2), width=Inches(6), height=Inches(0.5),
         size=14, bold=True, color=ACCENT)
    text(s, big_title,
         left=Inches(0.7), top=Inches(2.9), width=Inches(6), height=Inches(2.2),
         size=44, bold=True, color=PRIMARY, line_spacing=1.15)
    text(s, supporting_text,
         left=Inches(0.7), top=Inches(5.3), width=Inches(6), height=Inches(1.5),
         size=16, color=TEXT, line_spacing=1.4)
    if page_no is not None and total is not None:
        page_number(s, page_no, total)
    return s


def slide_close(prs, takeaway, cta=None):
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, prs.slide_width, prs.slide_height, fill=PRIMARY)
    # Bold right-edge bar mirrors the cover's left-edge — bookends the deck.
    rect(s, prs.slide_width - Inches(0.4), Inches(2.6), Inches(0.4), Inches(3.5), fill=ACCENT)
    text(s, takeaway,
         left=Inches(1), top=Inches(2.9), width=Inches(11.3), height=Inches(1.8),
         size=42, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    if cta:
        text(s, cta,
             left=Inches(1), top=Inches(4.6), width=Inches(11.3), height=Inches(0.9),
             size=22, color=ACCENT, align=PP_ALIGN.CENTER)
    return s

# ── Build the deck ───────────────────────────────────────────────────
# CRITICAL: pick the right builder per slide. Bullets are the LAST resort.
# Refer to the "Slide-type → component" table at the top of this skill.
#
# Example for a "10-slide product overview" deck — note how almost NO slides
# use plain bullets. Each has a specific visual:

slide_cover(prs, "Lyzr AI", "Enterprise AI Agent Platform — for VP Engineering")

# Slide 2 — frame the problem as a single thesis (NOT a bulleted "challenges")
slide_big_statement(
    prs,
    "Production AI agents need infrastructure that LangChain wasn't built for.",
    attribution="The gap between prototype and production",
)

# Slide 3 — comparison table (NOT bullets explaining why-langchain-is-bad)
slide_comparison(
    prs,
    heading="Why teams hit a wall at scale",
    left_label="LangChain / CrewAI",
    left_rows=[
        "Cloud-only — security teams block",
        "No SOC2; manual compliance overhead",
        "Model lock-in via tight API coupling",
        "Orchestration breaks past ~10 agents",
        "DIY observability + state mgmt",
    ],
    right_label="Lyzr AI",
    right_rows=[
        "On-prem / VPC deployment",
        "SOC2 Type II out of the box",
        "LLM-agnostic — swap model, not code",
        "Optimized for 100+ concurrent agents",
        "Built-in OpenTelemetry + Prometheus",
    ],
)

# Slide 4 — three pillars
slide_three_pillars(
    prs,
    heading="The three things that matter",
    pillars=[
        ("Enterprise-ready", "On-prem deployment, SOC2 Type II, SSO/SAML, audit logs"),
        ("LLM-agnostic", "OpenAI, Anthropic, Bedrock, Azure — unified gateway, no rewrites"),
        ("Production scale", "100+ agents, sub-second routing, full observability"),
    ],
)

# Slide 5 — architecture (NOT a bulleted "tech stack")
slide_architecture(
    prs,
    heading="Reference architecture",
    layers=[
        ("Application", ["Agent UI", "Custom apps", "MCP clients"]),
        ("Control plane", ["Kubernetes", "Helm", "Quotas + RBAC"]),
        ("Agent runtime", ["Isolated workers", "Tool sandbox", "Memory store"]),
        ("LLM gateway", ["OpenAI", "Anthropic", "Bedrock", "Azure"]),
        ("Infra", ["Postgres", "Redis", "Prometheus", "OpenTelemetry"]),
    ],
)

# Slide 6 — timeline (NOT a bulleted "migration plan")
slide_timeline(
    prs,
    heading="From LangChain to production in 6-8 weeks",
    phases=[
        ("Week 1", "Pilot deploy in staging VPC"),
        ("Week 2-3", "Auto-convert LangChain chains"),
        ("Week 4", "Parallel test — validate parity"),
        ("Week 5-6", "Blue/green production cutover"),
        ("Week 7+", "Scale + enable multi-model routing"),
    ],
)

# Slide 7 — big number (NOT a bulleted "ROI breakdown")
slide_big_number(prs, "67%", "Faster time-to-production",
                 context_line="vs. self-hosted LangChain across 12 enterprise migrations")

# Slide 8 — customer quote (NOT a bulleted "case studies")
slide_quote(
    prs,
    quote="We went from 18-day deployment cycles to 6 days, with zero compliance blockers. Lyzr's on-prem option was the only reason this got past Security.",
    who="Maria Chen",
    role_company="VP Engineering, TechCorp",
)

# Slide 9 — process flow (NOT a bulleted "how it works")
slide_process_flow(
    prs,
    heading="How a request flows through Lyzr",
    steps=[
        ("Receive", "API call from your app or MCP client"),
        ("Route", "LLM gateway picks the cheapest capable model"),
        ("Execute", "Sandbox runs the agent with quotas + telemetry"),
        ("Return", "Response + cost + audit log to your app"),
    ],
)

# Slide 10 — close with CTA
slide_close(prs, "Stop fighting infrastructure. Ship agents.",
            cta="Book a 30-min PoC scoping call →")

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

## Mandatory QA pass (before claiming done)

After saving the .pptx, run this verification — **assume problems exist; if you find none on the first scan, you weren't looking hard enough**.

### Step 1 — Extract the deck as text

The cleanest way is `markitdown` (Microsoft's pptx→markdown converter). Install once, then extract:

```bash
pip install --quiet --user markitdown 2>&1 | tail -2
python3 -c "from markitdown import MarkItDown; print(MarkItDown().convert('your-deck.pptx').text_content)" > /tmp/deck-text.txt
```

If `markitdown` isn't available (network failure, sandbox restriction), fall back to grepping the raw XML:
```bash
unzip -p your-deck.pptx 'ppt/slides/slide*.xml' | grep -oE '<a:t>[^<]+</a:t>' | sed 's/<[^>]*>//g'
```

### Step 2 — Grep for AI tells / placeholders

Look for any of these. If found, fix and re-generate:

```bash
grep -iE "lorem|ipsum|placeholder|your (content|text|company|product) here|sample text|TBD|TODO|xxxx|this slide (will|outlines)|in this section we|coming soon" /tmp/deck-text.txt
```

Also check for the structural patterns that mark AI-generation:
- More than 4 consecutive slides with the same layout (count the slide images via `ls ppt/media/` or by inspecting your script).
- A title slide where the subtitle is "Subtitle" or "Audience or Date" (didn't get personalized).
- A close slide where the CTA is "What's the next step?" (template default).

### Step 3 — Visual variety check

For a deck of N slides, you should be using at least `min(6, N-2)` DIFFERENT builders. If your deck is 10 slides and you only used 3 distinct builders, re-think it — there's a "go-to" you're over-using.

### Step 4 — Iterate

If any check failed, fix the script and re-run. Keep iterating until a complete pass finds nothing.

Only claim done when ALL of these are clean. Don't ship the half-baked one.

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
