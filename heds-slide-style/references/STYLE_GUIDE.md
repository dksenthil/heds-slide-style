# HeDS Slide Style Guide (2026)

One theme for every HeDS presentation. Open `HeDS_theme_2026.potx` (File > New from template) and
pick a layout. Do not restyle by hand: if something needs changing, change it in the theme/master so
every deck stays identical. `HeDS_theme_demo.pptx` shows every layout and component.

Derived from: the HeDS LaTeX-style reference slide (navy band, light-blue boxes, red accent; the decorative arc was dropped),
`SOP_final_backup.pptx` (callout cards, takeaway bars, tables), and Crameri et al. 2020 for colour use.

## 1. Canvas
- 16:9, 13.333 x 7.5 in. (The old `HeDS_slide_template` was 16:10 and stock Aptos; this theme replaces it.)
- Side margins 0.6 in. Content area: 1.3 in from top to 6.65 in. Gap between blocks 0.35 in.
- Footer (D2R, HeDS, slide number, McGill) and the title band come from the master. Never add them by hand.

## 2. Colour (theme colours: pick from the PowerPoint colour menu, never type hex)
| Role | Name | Hex | Use |
|---|---|---|---|
| Text 1 | Ink | `#262626` | Body text |
| Dark 2 | Navy | `#1D2C4D` | Title band, headings, outlines, arrows |
| Light 2 | Ice | `#EFF3FC` | Default box fill |
| Accent 1 | HeDS blue | `#4C81C7` | Bullets, shapes, plot series (fills only; 4.0:1 on white) |
| Accent 2 | Red | `#A4373D` | Alerts, "evolves into" links, highlight series |
| Accent 3 | Teal | `#1B7A6E` | Success, takeaway |
| Accent 4 | Amber | `#C27803` | Caution (borders and fills only) |
| Accent 5 | Orange | `#D55E00` | Single-point highlight in plots |
| Accent 6 | Deep blue | `#2F5DA8` | Blue text, links, big numbers (6.5:1 on white) |
| Grey | Caption grey | `#666666` | Captions, sources (5.7:1 on white) |

Callout boxes (fill / border / text): all text pairs pass WCAG AA (>= 4.5:1).
| Box | Fill | Border | Text |
|---|---|---|---|
| Info (default) | `#EFF3FC` | `#99B4DF` | `#1D2C4D` |
| Alert | `#F7EDEE` | `#A4373D` | `#A4373D` |
| Success / takeaway | `#ECFDF5` | `#1B7A6E` | `#146B5F` |
| Caution | `#FFFBEB` | `#C27803` | `#8A5300` (not the amber: 3.4:1) |
| Neutral | `#F5F6FB` | `#CBD5E1` | `#262626` |

Gradients: only the hero gradient, navy `#1D2C4D` to `#2B4A80` at 45 degrees (title and section backgrounds,
hero bars, white text). Shape Styles "Subtle / Intense" in PowerPoint use the theme's matching gradients.
No other gradients, no shadows (the theme has none), no rainbow.

Data colours: sample and group colours come from the project's `colors.yaml`, never from the theme
(see the `color-palette-guide` skill). Continuous scales follow the Crameri guide.

## 3. Type (Arial only, set in the theme: major = minor = Arial)
| Element | Size | Weight / colour |
|---|---|---|
| Title (in band) | 28 pt | Bold, white. One line, a message ("Two outbreaks share one GP"), <= 60 characters |
| Title slide title | 40 pt | Bold, white |
| Subtitle / section line | 22 / 20 pt | Regular, `#CFE0F7` |
| Body level 1 / 2 / 3 | 20 / 18 / 16 pt | Regular, ink. Bullets are blue; level 2 uses an en dash |
| Box heading | 18-22 pt | Bold, navy |
| Box text | 16 pt | Regular |
| Big number | 40 pt | Bold, deep blue; label 16 pt grey |
| Caption / source | 14 pt | Italic, grey |
| Slide number | 14 pt | Regular |
Floor is 14 pt, everywhere (your global +2 rule). If text does not fit, cut words or split the slide; do not shrink below 14 pt.
Left-align body text. Centre only titles on the title slide, text inside process boxes, and big numbers.
Bold for emphasis; no underline, no all-caps except the TAKEAWAY label, no WordArt.

## 4. Layouts (Home > Layout)
| Layout | Use it for |
|---|---|
| HeDS Title | Opening slide. Title, subtitle, presenter/date. White logo strip |
| Section Header | Divider with a one-line question for the section |
| Title + Content | Default: a claim and 2-3 supporting bullets |
| Two Columns | Two parallel lists |
| Comparison | Two items with headed columns (reference vs outbreak) |
| Figure + Text | One figure (left, 6.9 in) and the message in words |
| Full Figure + Caption | Wide plot or gel, caption and source below |
| Process Flow (3 steps) | Pipelines: framed name, three boxes with arrows, two notes below (the NeKTAR slide) |
| Content + Takeaway | Ends with one green TAKEAWAY bar |
| Title Only (free canvas) | Custom diagrams, tables, schematics |
| Blank (footer only) | Full-bleed images, closing slide |
One idea per slide. Every slide gets a visual (figure, diagram, table, big number) where one exists.
Never move or resize a title or footer element; use a different layout instead.

## 5. Components
- **Boxes:** rounded rectangle, 1.5 pt border, no shadow. New shapes already default to Info style.
  Change style by picking the colours in section 2, not by eye-dropping.
- **Arrows / connectors:** navy, 2.25 pt, triangle head. Red italic "evolves into" for a branch or successor.
- **Flowcharts:** colour by node type, at most 4-5 types; light fill, dark text; label yes/no, never colour alone.
- **Tables:** table style "HeDS Table" (navy header, white bold text, light-grey banding, hairline rules). 16 pt.
- **Takeaway bar:** one per slide, bottom, always the last element. Starts with "TAKEAWAY:".
- **Highlighting text:** bold or the red alert colour; never yellow highlighter.
- **Figures:** Arial, min 14 pt, no top/right spines, series colours from `colors.yaml`, export at 300 dpi at the size shown.

## 6. Logos
D2R, HeDS and McGill sit in the footer and come from the master. The title band is plain navy: no arc or ring graphic.
McGill is a 230 px raster, so keep it at the master size; a vector or larger copy would sharpen it.

## 7. Checklist before sharing
1. Built from the HeDS template, no hand-typed hex colours or fonts other than Arial.
2. Title is a one-line message; nothing smaller than 14 pt.
3. Every figure uses the project's `colors.yaml`; text on fills passes 4.5:1.
4. One takeaway per slide at most; no overflow, no leftover prompt text.
5. Export PDF and glance at every slide.

## 8. Moving an old deck onto the theme
Open the old deck, Design > Themes > Browse for `HeDS_theme_2026.potx` (or paste slides with "Use destination theme"),
then re-assign each slide's layout (Home > Layout) and delete hand-made title bars and footers. Colours typed as hex
in old decks (e.g. `#1F2452`, `#2F3470`, `#DC1F30`) should be replaced with the palette above.
