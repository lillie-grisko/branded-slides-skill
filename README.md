# Create a Snowflake Branded Deck

A [Cortex Code](https://docs.snowflake.com/en/user-guide/cortex-code/cortex-code) skill that generates Snowflake-branded PowerPoint presentations using the official January 2026 template.

## What It Does

- Converts any content (briefs, meeting notes, research) into on-brand Snowflake slide decks
- Uses the official Snowflake PowerPoint template with correct placeholder mappings for 15 recommended layouts
- Enforces Snowflake brand guidelines: colors, fonts, spacing, and design rules
- Generates `.pptx` files via `python-pptx`

## Prerequisites

- [Cortex Code](https://docs.snowflake.com/en/user-guide/cortex-code/cortex-code) installed and configured
- The Snowflake PowerPoint template at `~/.snowflake/cortex/brand/snowflake-template.pptx`
- Python with `python-pptx` installed (`pip install python-pptx`)

## Installation

Copy the skill into your Cortex Code skills directory:

```bash
mkdir -p ~/.snowflake/cortex/skills/branded-slides
cp SKILL.md ~/.snowflake/cortex/skills/branded-slides/SKILL.md
```

## Usage

In Cortex Code, ask to create a presentation:

> "Create a deck summarizing our Q1 results"

> "Turn this account brief into slides"

> "Build a presentation for my customer meeting"

The skill will:

1. Read your source content
2. Propose a slide outline for your approval
3. Generate the `.pptx` file to `~/Desktop/`
4. Let you review before finalizing

## Supported Layouts

| Category | Layouts | Use For |
|----------|---------|---------|
| Title Slides | 13–17 | Hero slides, section openers |
| Content | 0, 5–8 | Single/multi-column content |
| Special | 9, 11, 18, 23, 26, 27 | Agenda, quotes, thank you |

## Brand Colors

| Color | Hex |
|-------|-----|
| Snowflake Blue | `#29B5E8` |
| Dark Navy | `#11567F` |
| White | `#FFFFFF` |
| Light Gray | `#F4F4F4` |
| Dark Text | `#333333` |
| Violet | `#6E56CF` |

## Related Skills

- [use-case-prep-skill](https://github.com/lillie-grisko/use-case-prep-skill) — Prepare for customer conversations with use case research and talk tracks

## Author

Lillie Grisko ([@lillie-grisko](https://github.com/lillie-grisko))
