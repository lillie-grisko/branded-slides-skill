---
name: Create a Snowflake Branded Deck
description: "Create Snowflake-branded PowerPoint presentations using the official 2026 template. Use when: creating slides, building decks, making presentations, converting content to slides. Triggers: slides, presentation, deck, pptx, powerpoint, branded slides, branded deck."
---

# Branded Slides Skill

Create Snowflake-branded PowerPoint presentations using the official January 2026 template.

## Template

- **Path:** `~/.snowflake/cortex/brand/snowflake-template.pptx`
- **Dimensions:** 10.0" × 5.625" (widescreen 16:9)
- **Layouts:** 29 total (15 recommended below)

## Layout Reference with Placeholder Indices

### Title Slides (Hero / Section Openers)

| Layout | Name | Placeholders | Notes |
|--------|------|-------------|-------|
| 13 | Data Cloud_1_1 | `0`=Main Title, `2`=Subtitle, `3`=Date | Dark bg, large centered title |
| 14 | Data Cloud_1_1_3_2 | `0`=Main Title, `2`=Subtitle, `3`=Date | Dark bg variant |
| 15 | Data Cloud_1_1_3_1 | `0`=Main Title, `2`=Subtitle, `3`=Date | Dark bg variant |
| 16 | Data Cloud_1_1_2 | `0`=Main Title, `2`=Subtitle, `3`=Date | **Recommended** title slide |
| 17 | Data Cloud_1_1_1 | `0`=Main Title, `2`=Subtitle, `3`=Date, `12`=Slide# | With slide number |

**Usage:** `slide.placeholders[0].text = "Presentation Title"` / `slide.placeholders[2].text = "Subtitle"` / `slide.placeholders[3].text = "March 2026"`

### Content Slides

| Layout | Name | Placeholders | Notes |
|--------|------|-------------|-------|
| 0 | Multi-use | `0`=Title, `1`=Subtitle, `12`=Slide# | Title + subtitle only (no body) |
| 5 | One Column | `0`=Title, `1`=Body, `2`=Subtitle, `12`=Slide# | **Most common** content slide |
| 6 | Two Column | `0`=Title, `1`=Body Left, `2`=Body Right, `3`=Subtitle, `12`=Slide# | Side-by-side comparison |
| 7 | Three Column | `0`=Title, `1`=Col1, `2`=Col2, `3`=Col3, `4`=Subtitle, `12`=Slide# | Three-way comparison |
| 8 | Four Column | `0`=Title, `1`–`4`=Cols, `5`=Subtitle, `12`=Slide# | Dashboards, 4 metrics |

**Usage:** `slide.placeholders[0].text = "Slide Title"` / `slide.placeholders[1].text_frame` for body bullets

### Special Layouts

| Layout | Name | Placeholders | Notes |
|--------|------|-------------|-------|
| 9 | Agenda | `1`=Agenda Label (body), `2`=Agenda Items (body), `12`=Slide# | Label top-left, items right |
| 11 | Split | `0`=Title, `1`=Left Desc (body), `2`=Right Body, `12`=Slide# | Left title area + right content |
| 18 | Quote - Violet | `1`=Body | Full-bleed statement, violet bg, **no slide#** |
| 23 | Quote + Attribution | `1`=Body (quote), `2`=Attribution (subtitle), `12`=Slide# | Quote with source |
| 26 | Custom | `0`=Title, `12`=Slide# | Blank canvas with title bar |
| 27 | Thank You | `1`=Body | Closing slide |

### Skippable Layouts

Layouts 1–4 are minor variants of layout 0 (Multi-use). Layouts 10, 12, 19–22, 24–25, 28 are near-duplicates of layouts above. Use the recommended layouts unless you need a specific visual variant.

## Brand Colors

| Name | Hex | RGB | Use For |
|------|-----|-----|---------|
| Snowflake Blue | #29B5E8 | (41, 181, 232) | Primary headings, accents, icons |
| Dark Navy | #11567F | (17, 86, 127) | Secondary headings, dark text on light bg |
| White | #FFFFFF | (255, 255, 255) | Text on dark backgrounds |
| Light Gray | #F4F4F4 | (244, 244, 244) | Subtle backgrounds, table alternating rows |
| Dark Text | #333333 | (51, 51, 51) | Body text |
| Violet | #6E56CF | (110, 86, 207) | Accent, quote slide text |

## Brand Fonts

- Use fonts embedded in the template — do NOT override font families
- **Body text:** 14–18pt
- **Bullet text:** 12–16pt
- **Titles:** Inherit from template placeholder formatting

## Workflow

1. **Read the source content** — Ask the user what content to convert if not provided.
2. **STOPPING POINT — Confirm slide outline with user before generating.**
3. **Generate the PPTX** — Use the code pattern below. Rules:
   - One key idea per slide
   - 6–8 words per bullet, max 5–6 bullets per slide
   - Start with title slide (layout 16), end with Thank You (layout 27)
   - Use quote layouts (18 or 23) as section dividers between major sections
   - Embrace white space — do not clutter
4. **Save** — Default to `~/Desktop/`. Tell the user the file path.
5. **STOPPING POINT — Let user review the generated file.**

## Code Pattern

```python
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
import os

BRAND = {
    "blue": RGBColor(0x29, 0xB5, 0xE8),
    "navy": RGBColor(0x11, 0x56, 0x7F),
    "white": RGBColor(0xFF, 0xFF, 0xFF),
    "gray": RGBColor(0xF4, 0xF4, 0xF4),
    "dark": RGBColor(0x33, 0x33, 0x33),
    "violet": RGBColor(0x6E, 0x56, 0xCF),
}

template_path = os.path.expanduser("~/.snowflake/cortex/brand/snowflake-template.pptx")
if not os.path.exists(template_path):
    raise FileNotFoundError(f"Template not found: {template_path}")

prs = Presentation(template_path)

# Remove template example slides
while len(prs.slides) > 0:
    rId = prs.slides._sldIdLst[0].rId
    prs.part.drop_rel(rId)
    del prs.slides._sldIdLst[0]


def add_title_slide(title, subtitle="", date=""):
    slide = prs.slides.add_slide(prs.slide_layouts[16])
    slide.placeholders[0].text = title
    if subtitle:
        slide.placeholders[2].text = subtitle
    if date:
        slide.placeholders[3].text = date
    return slide


def add_content_slide(title, bullets, subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.placeholders[0].text = title
    if subtitle:
        slide.placeholders[2].text = subtitle
    tf = slide.placeholders[1].text_frame
    tf.clear()
    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = bullet
        p.font.size = Pt(16)
        p.font.color.rgb = BRAND["dark"]
        p.level = 0
    return slide


def add_two_column_slide(title, left_bullets, right_bullets, subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.placeholders[0].text = title
    if subtitle:
        slide.placeholders[3].text = subtitle
    for ph_idx, bullets in [(1, left_bullets), (2, right_bullets)]:
        tf = slide.placeholders[ph_idx].text_frame
        tf.clear()
        for i, bullet in enumerate(bullets):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = bullet
            p.font.size = Pt(14)
            p.font.color.rgb = BRAND["dark"]
    return slide


def add_section_divider(text):
    slide = prs.slides.add_slide(prs.slide_layouts[18])
    slide.placeholders[1].text = text
    return slide


def add_thank_you(text="Thank you"):
    slide = prs.slides.add_slide(prs.slide_layouts[27])
    slide.placeholders[1].text = text
    return slide


# === Build the deck ===
add_title_slide("Presentation Title", "Subtitle goes here", "March 2026")
add_content_slide("Key Takeaways", [
    "First important point",
    "Second important point",
    "Third important point",
])
add_section_divider("Deep Dive")
add_two_column_slide("Comparison", ["Left point 1", "Left point 2"], ["Right point 1", "Right point 2"])
add_thank_you("Thank you!\nquestions@snowflake.com")

output_path = os.path.expanduser("~/Desktop/presentation.pptx")
prs.save(output_path)
```

## Example: Converting a Brief into Slides

**Input:** A 5-section account brief
**Output structure:**

| Slide # | Layout | Content |
|---------|--------|---------|
| 1 | 16 (Title) | Account name, "Conversation Prep", date |
| 2 | 5 (Content) | Account overview bullets |
| 3 | 18 (Divider) | "Use Case Opportunities" |
| 4 | 6 (Two-Col) | Current vs. Recommended workloads |
| 5 | 5 (Content) | Customer stories / proof points |
| 6 | 18 (Divider) | "Competitive Landscape" |
| 7 | 5 (Content) | Competitor positioning bullets |
| 8 | 5 (Content) | Talk track / discovery questions |
| 9 | 27 (Thank You) | Next steps + contact info |

## Design Rules

1. Embrace white space — do not clutter slides
2. One idea per slide
3. Use imagery over text where possible
4. Keep bullets short (6–8 words)
5. Max 5–6 bullets per slide
6. Do not stretch or distort logos
7. Use brand colors only — no off-brand colors
8. Section dividers (quote/violet layouts) between major sections for visual contrast
