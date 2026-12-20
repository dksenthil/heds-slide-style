---
name: heds-slide-style
description: HeDS presentation theme and style guide (16:9, Arial, plain navy title band (no arc), D2R/HeDS/McGill footer, predefined layouts and callout boxes). Use this skill whenever creating, editing, restyling or reviewing a HeDS slide deck or any .pptx/.potx for the HeDS group, building a slide from a figure or diagram for a HeDS talk, or when the user mentions "HeDS slides", "HeDS template", "slide style", "theme", "title band", "takeaway box" or asks to make a presentation consistent. Also use it when a deck has mixed fonts, colours or title positions that should be unified. It overrides generic slide-design advice (palette, font pairing) from other skills, because the HeDS theme is fixed.
---

# heds-slide-style

The HeDS theme is fixed so every deck looks the same: font, colours, gradients, title band,
footer logos, layouts and callout boxes are defined once in the template, not per slide.
Full rules (palette with contrast, type scale, layout use, components, checklist):
read `references/STYLE_GUIDE.md` before designing anything non-trivial.

## Files
- `assets/HeDS_theme_2026.pptx`: empty template (no slides). Start every new deck from a copy of this.
- `assets/HeDS_theme_2026.potx`: same, as a PowerPoint template for the user (File > New from template).
- Canonical copies and build source: `~/Documents/HeDS_adminstrative/HeDS_theme/` (includes
  `HeDS_theme_demo.pptx` showing every layout and component).

## Building or editing a deck
1. Copy the template, open with python-pptx: `Presentation("HeDS_theme_2026.pptx")`. Do not use pptxgenjs or a blank
   deck: they cannot inherit the master, so fonts and colours would drift.
2. Pick layouts by name; fill placeholders by index, never by drawing text boxes where a placeholder exists.

   | Layout name | Placeholders (idx) |
   |---|---|
   | HeDS Title | title, 1 subtitle, 13 presenter/date |
   | Section Header | title, 1 text |
   | Title + Content | title, 1 content |
   | Two Columns | title, 1 left, 2 right |
   | Comparison | title, 1 left heading, 2 left, 3 right heading, 4 right |
   | Figure + Text | title, 1 picture, 2 text |
   | Full Figure + Caption | title, 1 picture, 2 caption |
   | Process Flow (3 steps) | title, 1 name, 2-4 step boxes, 5-6 notes |
   | Content + Takeaway | title, 1 content, 2 takeaway ("TAKEAWAY: ...") |
   | Title Only (free canvas) | title |
   | Blank (footer only) | none |
3. Titles are one-line messages (<= 60 chars). Text floor is 14 pt; if it does not fit, cut words or split the slide.
4. Free-form shapes use the theme colours (callout boxes: Info, Alert, Success, Caution, Neutral with the exact
   fill/border/text triples in the guide). New shapes already default to the Info style. Tables: set the table
   style id to `{8A4B1D3E-5C2F-4E7A-9B61-4D2E7F0A1C53}` ("HeDS Table").
5. Figures: Arial, min 14 pt, series colours from the project's `colors.yaml` (see `color-palette-guide`),
   300 dpi at the size shown. Do not use the theme palette for sample/group colours.
6. Never move or restyle the title band, logos or slide number; they live on the master. Do not add accent
   lines under titles, shadows, extra gradients or WordArt.

## Moving an existing deck onto the theme
Apply the layout to each slide (`slide.slide_layout` cannot be reassigned in python-pptx; rebuild the slide on the
right layout and copy its content), remove hand-made title bars/footers, and replace typed hex colours
(e.g. 1F2452, 2F3470, DC1F30) with the palette in the guide.

## QA
Render to PDF (`soffice --headless --convert-to pdf`, then `pdftoppm -r 90 -png`) and look at every slide: title on one
line, nothing under 14 pt, >= 0.3 in between content and footer, text on fills >= 4.5:1
(`color-palette-guide/scripts/check_palette.py --contrast FG BG`), no leftover prompt text.
Also open once in PowerPoint if available; LibreOffice is more forgiving about theme XML.

## Notes
- The theme is 16:9 (13.333 x 7.5 in). The older `HeDS_slide_template` (16:10, stock Aptos) is superseded.
- The package contains D2R, HeDS and McGill logos: keep it private unless the user explicitly asks to publish.
