# ISS Mining visual rules

The full specification behind the skill. Every value here comes from an ISS source, listed at the end. Hex codes are exact; do not approximate them.

## 1. Colour

### Core palette

| Name | Hex | Use |
|---|---|---|
| Copper | `#DE7219` | The accent: rules, borders, bullets, labels |
| Copper-bright | `#F08A2D` | The live accent: the logo mark, the small label above a title, the full stop that ends a title |
| Copper-deep | `#B24304` | Pressed or deep states. Rare |
| Copper-glow | `#FDBB7C` | A rare highlight |
| Onyx | `#0B0C0D` | Primary ink on a light page |
| Void | `#060607` | The dark ground (covers, slides, screen pieces) |
| Azure | `#333F48` | The only cool colour. Links |
| Graphite | `#605D5B` | Secondary ink; thin lines derive from it |
| Paper | `#F6F6F6` | Type on a dark ground |

### Tints for a light page (already worked out; use these, do not mix your own)

| Name | Hex | Use |
|---|---|---|
| Hairline | `#B7B6B5` | Thin rules between table rows, under headings, above the footer |
| Soft rule | `#DCDCDC` | The lightest divider |
| Accent tint | `#F4EBE4` | The background of a callout |
| Paper-2 | `#EBEBEB` | The background of a code block or secondary fill |
| Soft ink | `#8A8785` | The quietest text |

### Tints for a dark ground

| Name | Hex | Use |
|---|---|---|
| Paper at 72% | `#B4B5B6` | Secondary type, subtitles |
| Paper at 45% | `#77787A` | Keys, fine print |
| Paper at 20% | `#3B3B3C` | Thin lines, the corner ticks framing a cover |

### Signal colours (only where they carry that meaning)

| Meaning | Hex |
|---|---|
| Live, energized, on track | `#8AA870` |
| On hold, watch | `#DD8013` |
| At risk | `#CC6E52` |

### Proportion

About 80% ink, 15% paper, 5% copper. Copper is a mark, never a field. One copper element usually carries a page; two is often one too many.

## 2. Type

Two faces and never a third. The brand has no serif.

- **Inter**: every human voice. Titles, headings, body text.
- **JetBrains Mono**: every instrument voice. Figures, labels, captions, dates, status, the company name.

If a layout feels flat, change size, weight or spacing. Do not reach for another font.

| Role | Face | Weight | Letter-spacing | Case |
|---|---|---|---|---|
| Title or statement | Inter | 500 to 600 | −0.021em (−0.045em at cover size) | Sentence case |
| Small label above a title | JetBrains Mono | 500 | +0.28em | UPPERCASE |
| Figure | JetBrains Mono | 500 | −0.02em, tabular numerals | as written |
| Label or key | JetBrains Mono | 400 | +0.17em | UPPERCASE |
| Fine print, caption | JetBrains Mono | 400 | +0.16em | UPPERCASE |
| Company name | JetBrains Mono | 500 | +0.30em | `ISS MINING` |

**The copper full stop.** A cover title ends with a full stop set in copper-bright. It is the cheapest and most recognisable mark the brand has.

Both faces are open-licence (SIL OFL) and on Google Fonts. Web copies are in `assets/fonts/` for HTML pages; they cannot be installed for Word or PDF, which need the desktop TTF or OTF files.

## 3. The logo

**The mark** is the detection bracket reduced to a glyph: four corner brackets in copper-bright on a void square. It is the website's icon.

```svg
<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32">
  <rect width="32" height="32" fill="#060607"/>
  <path d="M6 13 V6 H13 M19 6 H26 V13 M26 19 V26 H19 M13 26 H6 V19" fill="none" stroke="#F08A2D" stroke-width="2.4"/>
</svg>
```

**The name** is always type, never a drawn file: `ISS MINING`, uppercase, widely spaced. Two settings are in use:

| Where | Setting |
|---|---|
| Documents, covers, footers of designed assets | JetBrains Mono 500, +0.30em |
| The website's navigation bar | Inter 600, +0.22em |

For any document or designed piece, use the first.

| File in `assets/logo/` | What it is | Use it for |
|---|---|---|
| `iss-mark.svg` | The original mark, vector | Anything that accepts SVG |
| `iss-mark-on-void-1024.png`, `iss-mark-on-void-256.png` | The mark as a dark square | App icons, avatars, a mark placed on a white page |
| `iss-mark-copper-transparent-1024.png` | The brackets alone, no ground | Placing on a void or onyx ground you have drawn |
| `iss-lockup-on-void.png` | The mark beside `ISS MINING`, as the document cover sets it | A header or sign-off on a dark piece |

Rules: keep it square and whole; never stretch, rotate, crop, recolour or outline it; never add a shadow or glow; never draw the brackets directly on white. There is no stacked version, no white version and no drawn wordmark. On the document cover the mark is 0.22 inch beside the name at 10 point.

## 4. A Word document (what the builder produces)

US Letter. Portrait margins 1.0 inch at the sides, 0.95 inch top and bottom. The page stays white, not paper grey, because a document is printed on white stock.

| Element | Setting |
|---|---|
| Cover | Void ground framed by four quiet corner ticks; the mark and `ISS MINING` at the top; a copper-bright label; the title in Inter 30 pt, paper, ending in a copper full stop; a subtitle; then a register block of DATE, VERSION, PREPARED FOR and CLASSIFICATION in mono beside a copper rule; a confidentiality line at the foot |
| Running header | `ISS MINING` in mono 7.5 pt graphite at the left, the document title in Inter at the right, a hairline beneath |
| Footer | The classification in mono at the left, `PAGE n OF n` at the right, a hairline above |
| Section heading | A mono index line above it (`01` then a copper label), Inter 17 pt bold, a hairline beneath |
| Second and third headings | Inter 12.5 pt and 10.5 pt, bold |
| Fourth-level label | JetBrains Mono 8 pt, uppercase, graphite |
| Body | Inter 10.5 pt, onyx, line spacing 1.32 |
| Bullets | A copper dot, then an en dash, then a middle dot at the deeper levels |
| Table | No outer box. Header in mono 7.5 pt uppercase graphite with a 1 pt copper rule beneath; rows in Inter 9 pt divided by hairlines; number columns in mono, right-aligned |
| Callout | A copper rule at the left, the accent tint behind, Inter italic |
| Caption | A copper mono index (`TABLE 01`, `FIGURE 01`) followed by the caption in JetBrains Mono 7.5 pt, graphite |
| Link | Azure |
| Source marker | A small copper number in brackets |

## 5. Slides and screen pieces

The dark ground is the brand's default for the website and decks; light is for documents. On a dark piece: void ground, paper type, the same two faces and the same proportion. There is no slide template yet, so build from these rules and keep each slide to one idea.

Three small marks are available, in order of usefulness:

- **The section index**: a number, a copper mono label at +0.24em, then a thin line running to the edge of the column. This is how ISS numbers things.
- **The hairline rule**: one thin grey line separating a statement from a footer.
- **The stake**: a thin copper vertical beside a statement. At most once per piece.

## 6. What the brand is not

No gradients as decoration. No glows. No glass effects. No shadows. No boxed containers. No 3D renders of data centres. No circuit-board motifs. No globes. No blue. No grain or noise overlays. No generated images of people and no generated portraits.

## Sources

| Source | Date read |
|---|---|
| ISS Mining design language (`00-assets/brand/issmining-design-language.md` in the ISS workspace; the website repository is upstream) | 2026-12-22 |
| ISS Mining Social Asset Brief, sections 2 and 3 (colour, proportion, type, the mark) | 2026-12-22 |
| The ISS document builder and its notes (`build_docx.py`, 2026-09-16), which record where each document setting came from | 2026-12-22 |
| The website's icon and stylesheet (the mark; the navigation wordmark) | 2026-12-22 |
