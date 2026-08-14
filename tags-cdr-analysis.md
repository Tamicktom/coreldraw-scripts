# Construction of `tags.cdr`

Visual reference for supermarket shelf tags (CorelDRAW 2024). This file is **not** used at runtime by `GenerateShelfTags`; it is the original artwork the generator approximates.

Measurements below come from the document package (ZIP/ZCF): XMP metadata, `META-INF/textinfo.xml`, document palette, per-object style JSON inside `content/data/page1.dat`, and axis-aligned bounding boxes stored with each named object. Corel internal units: **10 000 = 1 mm**, **254 000 = 1 in**. Font size in the JSON is the same unit; point size = `size × 72 / 254000`.

Approximate conversions use 1 in = 25.4 mm.

---

## Document

| Property | Value |
| --- | --- |
| Format | `application/x-vnd.corel.zcf.draw.document+zip` (CorelDRAW ZCF) |
| Application | CorelDRAW **2024** (`AppVersion` / `CoreVersion` 2600, build 101) |
| Locale / UI language | **1046** (Portuguese Brazil) |
| Author | Henrique Fonseca |
| Created / modified | 2026-08-14 01:04 / 01:12 (UTC−3) |
| Pages | **1** (unnamed) |
| Layers | **1** — `Camada 1` |
| Page size | **Letter / Carta**, portrait — **8.5 × 11 in** (215.9 × 279.4 mm) |
| Resolution | 300 × 300 dpi |
| Color mode | CMYK, **U.S. Web Coated (SWOP) v2**, rendering intent Relative Colorimetric |
| RGB profile (unused artwork) | sRGB IEC61966-2.1 |
| Fonts embedded | Yes (`Arial`, `Calibri`, `MS Gothic` listed as used) |
| Effects | None (no shadow, transparency, PowerClip, blend, contour, clone, …) |
| Guidelines / symbols / bitmaps | None |

The three tags sit **mostly on the pasteboard**, left of the page, top-aligned with each other. Tag-3 straddles the page’s left edge. They are a **shape library**, not a print layout.

Union of all artwork (same as XMP `ClipRect`):

- Left **−100.65 mm**, right **+10.29 mm**, top **132.33 mm**, bottom **110.00 mm**
- Overall **110.94 × 22.33 mm**

---

## What is on the page

Three variants of the same tag, named for the **integer digit count** of the price:

| Name | Sample integer | Role |
| --- | --- | --- |
| `tag-1` | `999` | 3-digit price |
| `tag-2` | `99` | 2-digit price |
| `tag-3` | `9` | 1-digit price |

There is **no `R$` text** anywhere in the file. Cents are always the artistic string `,99`. Product names are the placeholder `XXXXXXXXXXXXXX` (14 characters) on three lines.

Object census (XMP):

| Kind | Count | Notes |
| --- | --- | --- |
| Total filled shapes | 18 | 3 curves + 15 artistic texts |
| Groups | 9 | 3 tags + 3 `price` + 3 `description` |
| Curves | 3 | Red price bars (not rectangles) |
| Rectangles / ellipses | 0 | Bars were converted to curves |
| Artistic text | 15 | 0 paragraph frames |
| Uniform fills | 18 | Every shape |
| Outlines | 0 | `outline.width` = 0 on all of these objects |

Curve stats: **1 subpath** per bar, **13 nodes** per bar (39 nodes total). Consistent with a **rounded rectangle** converted to curves (not a sharp-corner rectangle primitive).

---

## Group hierarchy

Each tag is one group. Names are unique in the file except `row-2`, which is reused for **two** description lines (there is **no `row-3`**).

```
Camada 1
└── tag-N                          (group)
    ├── price                      (group)
    │   ├── (unnamed curve)        red bar
    │   ├── cents                  artistic text  ",99"
    │   └── main-price             artistic text  "999" | "99" | "9"
    └── description                (group)
        ├── row-1                  artistic text  "XXXXXXXXXXXXXX"
        ├── row-2                  artistic text  "XXXXXXXXXXXXXX"   (middle)
        └── row-2                  artistic text  "XXXXXXXXXXXXXX"   (bottom, not renamed)
```

Z-order: the `price` group is in front of `description` (it appears first in the page stream). Inside `price`, `cents` is stored before `main-price`.

---

## Color

Document palette (`color/docPalette.xml`):

| Name | CMYK (0–1 tints) | CMYK 0–100 | CMYK255 in file | Use |
| --- | --- | --- | --- | --- |
| Vermelho | `0, 1, 1, 0` | **0 / 100 / 100 / 0** | `0, 255, 255, 0` | Red bar fill |
| Preto | `0, 0, 0, 1` | **0 / 0 / 0 / 100** | `0, 0, 0, 255` | Description text |
| Branco | `0, 0, 0, 0` | **0 / 0 / 0 / 0** | `0, 0, 0, 0` | `cents` and `main-price` |

Fills are **uniform**, no overprint, no fountain/texture. Outline color is stored as RGB black but **width is 0** (no stroke). `HasRgbObjects` is true only because of those unused outline records.

---

## Typography

Live artwork uses **Calibri Bold** only. `Arial` and `MS Gothic` appear in default document styles (Latin / Far East fallbacks) and in XMP `FontsUsed`; they are **not** the latin face on the 15 text objects.

Calibri `weight` in the style JSON is **4096** (Corel bold flag for this font). Italic / underline / strikeout / overline are **0**. No superscript OpenType (`sups` is 0): the “superscript” cents look is **layout**, not a font feature.

| Object | Content | Size (JSON) | Size (pt) | Fill | `justify` | Frame width |
| --- | --- | --- | --- | --- | --- | --- |
| `cents` | `,99` | 78045 | **22.12 pt** | White | **3** (right) | 9.92 mm (fixed) |
| `main-price` | `999` / `99` / `9` | 170597 | **48.36 pt** | White | **1** (left) | 25.94 / 17.29 / 8.65 mm |
| Description ×3 | `XXXXXXXXXXXXXX` | 31214 | **8.85 pt** | Black | **2** (center) | 24.07 mm (fixed) |

`main-price` frame width scales **exactly** with digit count: 86464 units (8.65 mm) per digit. **Font size does not change** between 1-, 2-, and 3-digit tags.

`justify` in this JSON is **1 = left, 2 = center, 3 = right** (not the 0-based VBA `cdrAlignment` enum). Horizontal/vertical character shift is 0.

Text languages: `,99` is tagged **2057** (English UK); integers and placeholders are **1046** (Portuguese Brazil). All 15 objects are **artistic text**, one line each (15 lines, 15 words, 141 characters).

---

## Outer sizes (group bounding boxes)

All three tags share the **same vertical band**: top **132.33 mm**, bottom **110.00 mm**, height **22.33 mm** (0.879 in). They are **top- and bottom-aligned**.

| Group | Width | Height | Left | Right |
| --- | --- | --- | --- | --- |
| `tag-1` | **38.36 mm** (1.510 in) | 22.33 mm | −100.65 | −62.29 |
| `tag-2` | **29.12 mm** (1.146 in) | 22.33 mm | −52.46 | −23.34 |
| `tag-3` | **23.96 mm** (0.943 in) | 22.33 mm | −13.67 | +10.29 |

Gap `tag-1` → `tag-2`: **9.83 mm**. Gap `tag-2` → `tag-3`: **9.67 mm** (~10 mm).

On `tag-3`, the group width **equals** the description block (23.96 mm). The red bar is **narrower** than the text block, so the 1-digit tag’s overall width is driven by the description, not the bar.

---

## Vertical stack (same on every tag)

From top of the tag group:

| Band | Height | Top (mm) | Bottom (mm) |
| --- | --- | --- | --- |
| Padding above the bar | 0.93 mm | 132.33 | 131.40 |
| `price` group (bar + price text) | **11.16 mm** (0.439 in) | 131.40 | 120.24 |
| Gap bar → description | 2.35 mm | 120.24 | 117.89 |
| `description` group (3 lines) | **7.89 mm** (0.311 in) | 117.89 | 110.00 |

The description group sits on the **bottom** of the tag (no extra padding below the last line).

---

## Red bar (`price` group)

| Tag | Bar width | Bar height | Bar left | Bar right |
| --- | --- | --- | --- | --- |
| `tag-1` | **35.14 mm** | 11.16 mm | −98.29 | −63.15 |
| `tag-2` | **26.08 mm** | 11.16 mm | −50.10 | −24.02 |
| `tag-3` | **18.09 mm** | 11.16 mm | −9.97 | +8.13 |

Height is **constant**. Width grows with the integer. The unnamed curve’s fill is process red; no outline.

Width deltas: +7.99 mm from 1→2 digits, +9.06 mm from 2→3 digits (not a single constant step; the 3-digit bar is a bit wider than two extra “digit slots” of 8.65 mm).

The integer’s **left** edge matches the `price` group left. Cents’ **right** edge matches the `price` group right. There is **no extra left shape** (no triangular pointer in the bbox). Any “tab” seen in a low-resolution preview is the rounded red bar, not a separate object.

---

## Price text placement

### Integer (`main-price`)

| Tag | Glyph bbox W×H | Left | Right |
| --- | --- | --- | --- |
| `tag-1` (`999`) | 24.73 × 11.16 mm | −98.29 | −73.56 |
| `tag-2` (`99`) | 16.08 × 11.16 mm | −50.10 | −34.01 |
| `tag-3` (`9`) | 7.44 × 11.16 mm | −9.97 | −2.53 |

The integer uses the **full height** of the bar (11.16 mm). Left-aligned in its frame; the bar grows to the left as digits are added, while the right side of the bar stays tied to the cents.

### Cents (`cents`)

Identical on all three tags:

- Box **9.54 × 6.13 mm**
- Top **131.37 mm** (≈ bar top, 0.03 mm inset)
- Bottom **125.24 mm** — **does not** reach the bar bottom (5.00 mm of bar remains below)
- Right edge **flush** with the bar’s right

That is the superscript look: smaller type, parked in the **upper-right** of the bar, with a **~0.9 mm** horizontal gap between the integer’s right and the cents’ left (`tag-1`: −73.56 vs −72.68).

---

## Description block

Fixed on every tag:

| | |
| --- | --- |
| Group size | **23.96 × 7.89 mm** |
| Text frame width | 24.07 mm |
| Lines | 3 artistic texts, same string |
| Line box | **23.96 × 1.99 mm** each |
| Alignment in frame | Center (`justify` = 2) |
| Underline attribute | Off — **no** separate underline curves |

### Line positions (all tags, same Y)

| Object | Role | Top | Bottom |
| --- | --- | --- | --- |
| `row-1` | Line 1 (top) | 117.89 | 115.90 |
| `row-2` | Line 2 (middle) | 115.08 | 113.09 |
| `row-2` (duplicate name) | Line 3 (bottom) | 111.99 | 110.00 |

Gaps between line boxes: **0.82 mm** then **1.10 mm**. Center-to-center: about **2.81 mm** and **3.09 mm** (on the order of the 8.85 pt em).

### Horizontal relation to the bar

The description is **not** left-aligned to the tag in every variant; it stays a **fixed 23.96 mm** strip roughly under the bar, with a small left bias (~0.8 mm vs the bar center):

| Tag | Bar width | Desc vs bar |
| --- | --- | --- |
| `tag-1` | 35.14 mm | Text **narrower**; inset ~4.8 mm from bar left, ~6.3 mm from bar right |
| `tag-2` | 26.08 mm | Almost as wide as the bar (0.22 mm from bar left) |
| `tag-3` | 18.09 mm | Text **wider** than the bar; hangs 3.70 mm left and 2.16 mm right; **defines** the tag width |

There are **no** ruled lines under the names in this file. A faint “underline” in a tiny PNG preview is the row of `X` glyphs.

---

## Named objects (for macros)

From `META-INF/textinfo.xml` `ObjectNames`:

`cents`, `description`, `main-price`, `price`, `row-1`, `row-2`, `tag-1`, `tag-2`, `tag-3`

Useful for `DumpTagChildNames` / a clone-based filler:

- Pick `tag-1` / `tag-2` / `tag-3` by integer digits.
- Write the integer into **`main-price`**, cents (including the comma) into **`cents`**.
- Write wrapped name lines into the three texts inside **`description`** (`row-1`, then the two `row-2` objects in top-to-bottom order). Do not look for `row-3` or `R$`.

---

## Design rules (how a tag is built)

1. Draw a **rounded** process-red bar, height **11.16 mm**, no outline. Width follows the integer (about **18.1 / 26.1 / 35.1 mm** for 1 / 2 / 3 digits).
2. Put **Calibri Bold ~48.4 pt** white integer **left** in the bar, same size for 1–3 digits.
3. Put **Calibri Bold ~22.1 pt** white `,cc` in the **upper-right** of the bar (not OpenType superscript). Keep a small gap after the integer. Do **not** draw `R$`.
4. Below the bar, **2.35 mm** gap, then **three** centered **Calibri Bold ~8.85 pt** black lines in a **24 mm**-wide block. No underlines.
5. Group as `price` + `description` inside `tag-N`. Overall height **22.33 mm**. Overall width is `max(bar, 24 mm description)`.

---

## Versus the current VBA drawer

`DrawShelfTag` in `GenerateShelfTags.bas` is a **rough reconstruction**, not a measurement of this file. Main mismatches:

| | `tags.cdr` | `DrawShelfTag` today |
| --- | --- | --- |
| Font | Calibri Bold | Arial (bold on price, regular on description) |
| `R$` | Absent | Drawn, 9 pt |
| Integer size | 48.4 pt for 1–3 digits | 40 / 36 / 32 pt |
| Cents | 22.1 pt, upper-right | 14 pt |
| Description | 8.85 pt, centered, no rules | 8 pt, left, plus three stroked lines |
| Tag size | 22.33 mm tall; 24–38 mm wide | 1.52 × 2.35 in (~38.6 × 59.7 mm) |
| Bar | Converted rounded curve, ~11.2 mm tall | `CreateRectangle` with 0.06 in corner radii |

Use this document if the generator should move closer to the original artwork.

---

## Source files inside the `.cdr` ZIP

| Path | Role |
| --- | --- |
| `META-INF/metadata.xml` | Page, fonts, object counts, color profiles |
| `META-INF/textinfo.xml` | All text runs and object/layer names |
| `color/docPalette.xml` | Vermelho / Preto / Branco |
| `styles/document.cdss` | Default styles (Arial 24 pt artistic, etc.) |
| `content/data/page1.dat` | Shapes, bboxes, per-text style JSON |
| `font/fontTable.dat` + `embed/embedding0` | Embedded fonts |
| `previews/thumbnail.png` | Wide crop of the three tags |
| `previews/page1.png` | Full-page thumbnail (tags are a thin strip) |
