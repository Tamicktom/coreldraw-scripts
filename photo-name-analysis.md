# Photo filename vs Excel product-name analysis

Informal look at `C:\scripts\fotos` compared with the 81 products in `example.xlsx`. The goal is to see how names are structured so photo lookup can be improved.

Today the macro indexes **PNG stems only** and looks up with **normalized exact match** (`NormalizePhotoKey` + dictionary). Fuzzy matching is out of scope for v1; this note is research for a later, still-deterministic matcher.

## Corpus (this folder, 2026-08-14)

| What | Count |
| --- | --- |
| Files in `fotos/` (flat, no subfolders) | 10 061 |
| `.png` (what the macro indexes) | 9 491 |
| `.psd` | 559 |
| `.cdr` | 6 |
| `.tif` | 4 |
| Products in `example.xlsx` (same rules as the macro) | 81 |

PSD/CDR/TIF look like sources or leftovers. They never match unless a PNG with the same stem exists.

PNG stem length: median **30** characters / **5** words (min 1 word, max 16).

## How photo names are usually built

Most commercial files follow:

```
[date prefix]  [product words…]  [pack / size]
```

Examples:

- `1-3 ABACAXI GRAÚDO PEÇA.png` — day-month prefix, then the product
- `1-3 BISNAGUINHA SEVEN BOYS 300 GR.png` — prefix + brand + size
- `12-8-2026-ABACAXI PEÇA KG.png` — full date glued with a hyphen, no space
- `BANANA NANICA.png` — product only (Excel often adds `KG`)
- `MAIONESE SOYA SACHE 500 GR.png` — extra variant word vs Excel `MAIONESE SOYA 500 GR`

Casing is mixed (**56%** ALL CAPS, **36%** lowercase). The current key already lowercases, so casing is not the main miss.

Spaces separate words in **92%** of PNGs. Hyphens are common (**37%**) mostly because of date prefixes, not because names are kebab-case. Underscores are rare (**2.5%**) and often mark junk (`removebg-preview`, stock IDs).

### Date prefixes (the big structural difference vs Excel)

About **30%** of PNGs start with a calendar-looking prefix. Excel names in this sample **never** do (0 / 81).

| Prefix shape | PNGs | Share |
| --- | --- | --- |
| `D-M` then space or hyphen (`16-1 …`, `7-2 …`) | 2 558 | 27.0% |
| `D-M-YYYY` (`24-7-2026-…`, `12-8-2026-…`) | 322 | 3.4% |
| Either | 2 880 | 30.3% |

`NormalizePhotoKey` turns `-` into a space, so `1-3 ABACAXI GRAÚDO PEÇA` becomes `1 3 abacaxi graúdo peça`. The Excel key is `abacaxi graudo peça` (or with `ç`). Those strings never match.

The prefix is a **week/campaign date**, not a SKU. It should be stripped on the **photo** side only.

### Other filename noise

| Pattern | Approx. PNGs | Notes |
| --- | --- | --- |
| `removebg` / `preview` | 372 | Export leftover; same product often exists as a clean name too |
| Trailing `(2)`, `(3)` | 136 | Windows copy; treat as duplicate of the unnumbered stem |
| UUID-like | ~22 | Unusable for matching |
| `AF_…` / `.jpg` inside the stem | a handful | Pipeline leftovers |
| `+mu muke` | 1 | Odd `+xx` tag; not a real pattern |

### What the words themselves look like

After dropping a leading date, the first token is usually a **category noun**: `cerveja`, `biscoito`, `leite`, `sabao`, `macarrao`, `pao`, `papel`, `amaciante`, `refrigerante`, …

Pack/size tokens are the rule on disk, not the exception:

- **76%** of PNG names include a size/unit-like token (`500g`, `300 GR`, `1kg`, `500ml`, …)
- **57%** of Excel names do

Photos tend to be **more specific** than the weekly list: brand + variant + pack. Excel is the short shelf line, sometimes with **two SKUs in one cell** joined by `OU`.

## What Excel names look like (this sample)

All 81 products are plain words (no date prefix, no underscores). Typical shapes:

- Short produce: `BANANA NANICA KG`, `ABACATE KG`, `ALFACE MAÇO`
- Brand + size: `ARROZ ANCÉLI 5 KG`, `CAFÉ APORÉ 500 GR`
- Long / two products: `PÃO DE FORMA SEVEN BOYS 450 GR OU BISNAGUINHA SEVEN BOYS 300 GR`
- Cut options: `PRESUNTO ESTRELA PEÇA/PEDAÇO/FATIADO KG`

One list name contains an invisible character inside `CERVEJA` (`CERV` + BOM + `EJA`), which would break even a perfect string match until cleaned.

## What the macro does today

`NormalizePhotoKey`: trim, lowercase, drop `.png`, turn `_` and `-` into spaces, strip `\ / : * ? " < > |`, collapse spaces.

`LookupPhoto`: exact hit on that key. No accent folding, no date-prefix strip, no token overlap.

Because of extra spaces, a few files already collide after normalize (**37** duplicate keys). They are almost always the same product typed twice (`AMACIANTE  CONCENTRADO` vs `AMACIANTE CONCENTRADO`). The macro already warns on those.

## Match rates on `example.xlsx` (81 products × 9 491 PNGs)

| Strategy | Hits | Rate |
| --- | --- | --- |
| Current: exact normalized key | 9 | **11%** |
| Same + strip accents (`ç`/`á` → `c`/`a`) | 9 | 11% |
| Exact after dropping leading numeric/date tokens | 12 | 15% |
| Full Excel name (accentless) is a substring of a photo stem | 12 | 15% |
| Full photo stem is a substring of the Excel name | 42 | **52%** |
| Token Jaccard ≥ 0.70 | 22 | 27% |
| ≥ 80% of Excel tokens (minus stopwords) appear in one photo | 43 | **53%** |
| Every significant Excel token (≥3 letters, not stopwords) appears in one photo | 43 | **53%** |

Jaccard/containment used a capped token index, so those rates are **lower bounds**.

Accent folding alone does nothing here because the 9 exact hits already share spelling, and the rest fail on **extra words / dates / units**, not on `ç`.

### Exact matches that already work

These are the easy cases: same words, maybe double spaces.

- `ARROZ ANCÉLI 5 KG` → `ARROZ ANCÉLI  5 KG`
- `VINAGRE CASTELO 750 ML` → `VINAGRE CASTELO 750 ML`
- `DESODORANTE REXONA AEROSOL 150 ML`
- `TINTA PARA CABELO MAXTON`
- `LEITE FERMENTADO CANTO DE MINAS 900 GR`
- `REQUEIJÃO CANTO DE MINAS 200 GR`
- `KIWI BANDEJA 500 GR`
- `BATATA DOCE KG`
- `SALSICHA HOT DOG SADIA KG`

### Near misses (same product, extra or missing tokens)

Excel is often a **superset** of the photo (adds `KG`) or a **subset** (photo adds variant / date / pack wording).

| Excel | Closest PNG | What differs |
| --- | --- | --- |
| `BANANA NANICA KG` | `BANANA NANICA` | Excel has unit; photo does not |
| `ABACATE KG` | `ABACATE` / `ABACATE (2)` | same |
| `MAIONESE SOYA 500 GR` | `MAIONESE SOYA SACHE 500 GR` | extra variant |
| `CAFÉ APORÉ 500 GR` | `CAFÉ APORÉ VACUO 500 GR` | extra process word |
| `SABONETE FRANCIS LUXO 90 GR` | `SABONETE FRANCIS LUXO 90G` | `GR` vs `90G` |
| `DESINFETANTE PINHO BRIL 1 LT` | `20-5 DESINFETANTE PINHO BRIL 1L 1` | date prefix + `LT` vs `1L` |
| `AÇÚCAR CRISTAL SANTA ISABEL 5 KG` | `AÇÚCAR CRISTAL SANTA IZABEL PACOTE 5 KG` | **Isabel / Izabel** + `PACOTE` |
| `MILHO VERDE FUGINI SACHÊ 170 GR` | `milho verde fugini sache 170g` | accent + `GR` vs `170g` |
| `PRESUNTO ESTRELA PEÇA/PEDAÇO/FATIADO KG` | `7-10 presunto estrela peça pedaço kg` | slash options vs one cut |
| `LASANHA MARICOTA BOLONHESA 500 GR` | `24-7-2026-lasanha bolonhesa maricota 500g` | date + word order |

Token **containment** (Excel tokens found inside the photo) fits this better than Jaccard. Jaccard punishes extra photo words, which are normal.

### False friends (high overlap, wrong SKU)

A naive “best similar photo” **will pick the wrong product** unless brand/variant is required.

| Excel | Dangerous neighbor |
| --- | --- |
| `SHAMPOO DARLING 325 ML` | `SHAMPOO SEDA 325 ML` |
| `AZEITE … LA VIOLETERA 500 ML` | `AZEITE … LA ESPANOLA 500 ML` |
| `AZEITONAS VERDES LA VIOLETERA 500 GR` | `AZEITONAS VERDES CAMPO BELO 500 GR` |
| `MACARRÃO GALO AZUL 500 GR` | `MACARRÃO GALO SEMOLA VERMELHO 500 GR` |
| `BATATA PALITO ADORADAS 2 KG` | `30-4 BATATA PALITO TUCHE 2 KG` |
| `MOLHO DE TOMATE QUERO TRADICIONAL 240 GR` | `molho de tomate quero tradicional 300g` (same line, **wrong size**) |
| `BISCOITO LIANE 330 GR` | `BISCOITO LIANE 390 GR` |
| `PÃO DE ALHO SBR 400 GR OU MAX 300 GR` | `PÃO DE ALHO MARIA PACOTE 400 GR` |

Size mismatches and brand swaps are the failure mode to design around.

### Hard misses (weak or no art)

- `POLACA ALASCA SALGADA PEDAÇO OCEANI 1KG` — no plausible PNG
- `OVOS JALES BRANCOS 20 UNIDADES` vs `ovos 20` / `ovos 20 caipira` (brand + color missing)
- `MORANGO 250 GR` vs polpa/other strawberry SKUs
- `TÂMARA 200 GR` vs `12-8-2026-tamara 200g` (would work after date strip + accent fold + `GR`/`g`)
- `OU` combo lines: one Excel row, two photos (`PÃO DE FORMA … OU BISNAGUINHA …`)

## Recurring mismatch types

1. **Date prefix on disk, never in Excel** — `7-2`, `16-1`, `24-7-2026-`. Current normalize splits them into numeric tokens and blocks exact match.
2. **Photos longer than Excel** — `SACHE`, `VACUO`, `PACOTE`, `LV12 PG11`, bakery source.
3. **Excel longer than photos** — trailing `KG`, `UNIDADES`, cut options `PEÇA/PEDAÇO/FATIADO`, `OU` second product.
4. **Same amount, different spelling** — `90 GR` vs `90G`, `1 LT` vs `1L`, `500 GR` vs `500g`, `SACHÊ` vs `sache`.
5. **Accents** — `PEÇA`/`PECA`, `GRAÚDO`/`GRAUDO`, `TÂMARA`/`tamara`. Not the main miss by themselves.
6. **Spelling variants** — `ISABEL`/`IZABEL`, `DOWNY`/`DAWNY`, `IMPÉRIO` with a BOM in Excel.
7. **Junk stems** — `removebg-preview`, UUIDs, `(2)`.
8. **True missing PNG** — or only a `.psd`.

## Implications for a better lookup

Keep **exact match first** (the 11% that already work, including double-space variants after normalize). Then a **deterministic fallback**, not free-form fuzzy search:

1. **Strip a leading date** on the photo stem before indexing: `^\d{1,2}-\d{1,2}(-\d{4})?[-\s]*`. Do not strip dates from Excel (they do not appear there).
2. **Fold accents** and treat `_` / `-` / `/` as spaces. Collapse spaces (already done).
3. Drop Windows copy suffixes: ` (2)`, `-removebg-preview`.
4. Score with **token containment of Excel → photo**, not Jaccard. Extra photo words should not hurt much.
5. Drop stopwords (`de`, `da`, `do`, `com`) and maybe promo pack tokens (`lv12`, `pg11`) when scoring.
6. **Normalize units** to a small set: `gr`/`g`/`gramas` → `g`, `lt`/`l` → `l`, `ml` unchanged; keep the number (`500g` ≡ `500 gr`).
7. If several photos contain the Excel tokens, prefer the **fewest extra tokens** (or shortest stem), but:
   - **Require brand-like tokens** when Excel has them (`DARLING` must not match `SEDA`).
   - **Do not auto-pick** if size numbers disagree (`240` vs `300`, `330` vs `390`) — warn instead.
8. For `OU` rows, try each side of `OU` separately; one tag, first hit or warn that two arts exist.
9. Still **warn on ties** (37 duplicate keys already exist after normalize).
10. Full-string edit distance is low value until prefix-strip + containment + unit fold are in. The gap is extra tokens and dates, not typos. The dangerous errors are **wrong brand / wrong size**.

A containment matcher in this sample would land around **half** of the weekly list with a plausible file, vs **11%** exact. The remaining half is missing art, `OU` combos, or needs a human because the neighbor is a different SKU.

## Method notes

- Product rows follow the macro: skip header/promo, department = text in A with empty B, product = A + numeric price in B + `FRENTE`/`VERSO`.
- Photo listing is the flat `fotos` directory as of 2026-08-14.
- Token Jaccard/containment used an inverted index of tokens with length ≥ 3, so pairs that only share short tokens may be under-counted.
