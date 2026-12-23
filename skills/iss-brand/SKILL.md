---
name: iss-brand
description: Brand any ISS Mining document. Rules, logo, Word builder.
version: 1.0.0
author: ISS Mining, LLC
metadata:
  hermes:
    tags: [brand, documents, docx, logo, iss-mining]
    category: iss-mining
---

# ISS Mining brand

How to make anything you produce for ISS Mining look and read like ISS Mining: the colours, the two typefaces, the logo, the layout of a Word document, and the house voice. The skill carries the logo files and the builder that turns a markdown report into a finished, branded Word document.

## When to Use

Load this skill before you produce any of the following for ISS Mining:

- a Word document, PDF, report, memo, brief or one-pager
- a slide, a diagram, a chart or an HTML page
- an email or page that is designed (has a header, colour or the logo), as opposed to a plain message
- anything where someone asks for "the logo", "our colours", "our font" or "make it look like ours"

Plain chat messages and plain-text emails are not branded pieces. Do not add the logo, colour or imitation lettering to them. The house voice in `references/voice-and-content.md` still applies to what they say.

## Quick Reference

| Thing | Value |
|---|---|
| Accent | Copper `#DE7219`. Live accent copper-bright `#F08A2D` |
| Ink | Onyx `#0B0C0D`. Secondary ink graphite `#605D5B` |
| Dark ground | Void `#060607` |
| Light type on dark | Paper `#F6F6F6` |
| Links | Azure `#333F48` |
| Proportion | About 80% ink, 15% paper, 5% copper |
| Text face | Inter (headings and body) |
| Instrument face | JetBrains Mono (figures, labels, captions, dates, the company name) |
| Logo mark | `${HERMES_SKILL_DIR}/assets/logo/iss-mark.svg` (PNG copies beside it) |
| Logo with name | `${HERMES_SKILL_DIR}/assets/logo/iss-lockup-on-void.png` |
| Word builder | `python3 ${HERMES_SKILL_DIR}/scripts/build_docx.py in.md out.docx` |
| Document starter | `${HERMES_SKILL_DIR}/templates/document.md` |
| Full visual rules | `references/brand-spec.md` |
| Voice and wording rules | `references/voice-and-content.md` |

## Procedure

### 1. A Word document (the common case)

Write the content as markdown and let the builder do the design. Do not style a Word file by hand.

1. Copy `${HERMES_SKILL_DIR}/templates/document.md` and fill it in. The block at the top sets the cover:

   | Key | What it sets |
   |---|---|
   | `title` | Cover title and the running header |
   | `subtitle` | The line under the title |
   | `eyebrow` | The small copper label above the title, for example `MEMO` or `SITE BRIEF` (default `REPORT`) |
   | `date`, `version`, `prepared_for` | The rows of the register block on the cover |
   | `classification` | Cover and the footer of every page (default `CONFIDENTIAL`) |

2. Structure the body with `#` for each main section (the builder numbers them 01, 02 and so on), `##` and `###` beneath, and `####` for a small label. Use ordinary markdown for lists, tables, `> ` callouts and images. A line starting `Caption:` directly under a table, with no blank line between, becomes its caption. End with a `# Sources` section when you cite anything.
3. Build it:

   ```bash
   python3 ${HERMES_SKILL_DIR}/scripts/build_docx.py report.md report.docx
   ```

   The builder needs `python-docx` and `Pillow` (`pip install python-docx Pillow`). Add `--no-cover` or `--no-toc` for a short memo that needs neither a cover nor a contents page.
4. Make the PDF and look at it:

   ```bash
   soffice --headless --convert-to pdf report.docx
   ```

5. Check every page before you send it (see Verification). Fix the markdown and rebuild; never patch the Word file.

### 2. Anything else (slide, diagram, chart, HTML page, designed email)

There is no builder for these yet. Read `references/brand-spec.md` and apply it by hand:

1. Pick the ground. Documents and anything printed are light: white page, onyx ink. Slides, covers and screen pieces are dark: void ground, paper type.
2. Set every word in Inter or JetBrains Mono. Inter speaks; JetBrains Mono labels and counts. Never use a third face, and never a serif.
3. Use copper once or twice, as a mark: a rule, a label, a bullet, the full stop that ends a title. Never as a background, a fill or a colour for body text.
4. Separate things with thin grey lines and space. No boxes around content, no shadows, no gradients.
5. Place the logo as section 3 says.

### 3. Using the logo

The logo is the bracket mark: four copper-bright corner brackets on a void square. The company name is not a drawn file. It is always set in type as `ISS MINING`, uppercase, widely spaced.

- On a dark ground, use the mark with `ISS MINING` beside it in JetBrains Mono, paper colour, letter-spacing 0.30em. `iss-lockup-on-void.png` is that arrangement ready-made.
- On a white page, use the name in type alone (JetBrains Mono, graphite, small, as the document header does), or place the mark as its own dark square. The mark has only ever been drawn on void; do not recolour it or draw the brackets directly on white.
- For an app icon, avatar or favicon, use `iss-mark-on-void-1024.png` or `iss-mark-on-void-256.png`.
- To place the brackets on a void or onyx ground you have drawn yourself, use `iss-mark-copper-transparent-1024.png`.
- Keep the mark square and whole. Do not stretch it, rotate it, crop it, outline it, add effects, or change the copper.

To hand someone the logo, send the file itself by giving its path.

### 4. The words

Read `references/voice-and-content.md` before writing anything that leaves the company. In short: sober, plain, led by facts; short sentences; no hype words; never claim an operating campus, tenants or revenue; never name a counterparty or a site that has not been cleared for naming; every figure comes from the record with its date.

## Pitfalls

- **Too much copper.** A piece that is a third orange is off-brand however exact the hex code. One copper element usually carries the page.
- **A third typeface.** If Inter or JetBrains Mono is missing on the machine, the PDF falls back to another face, often a serif. Check with `fc-list | grep -i -E "inter|jetbrains"`. If they are missing, install both (open licence, Google Fonts) or set `font_sans:` and `font_mono:` in the document's top block to a sans and a mono that are installed. Never a serif.
- **Blue.** Copper's opposite is blue, and blue beside copper makes it look cheap. Azure `#333F48` for links is the only cool colour allowed.
- **Decoration.** No gradients, glows, shadows, glass effects, circuit patterns, globes, 3D data-centre renders or stock photos of people. Never generate a portrait.
- **Restyling the Word file by hand.** The builder uses named styles. Change the markdown and rebuild.
- **Wide tables.** A table of seven or more columns takes its own landscape page automatically. Do not put a page break in front of it.
- **A stale contents page.** If the document is edited in Word afterwards, its page numbers need refreshing (select all, then F9).
- **Inventing a logo.** There is no drawn wordmark, no stacked version and no white version. If a layout seems to need one, use the name in type.

## Verification

Before a branded piece goes to anyone:

1. Open the PDF and look at every page. No blank or nearly empty page, no heading alone at the foot of a page, no table row split across pages, no column too narrow to read.
2. Only two typefaces appear, and neither is a serif.
3. Copper appears as marks only, and the colours match the hex codes above exactly.
4. The header reads `ISS MINING`, the footer carries the classification and the page number, and the cover shows the right date, version and recipient.
5. Every figure matches its source, with the date it was true.
6. Nothing in it breaks `references/voice-and-content.md`, above all the rules on naming counterparties and sites.
7. If it is going outside ISS, a named person at ISS has approved that exact file.
