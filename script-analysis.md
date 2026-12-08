# GenerateShelfTags.bas — analysis and behavior-preserving improvements

Scope: [`GenerateShelfTags.bas`](GenerateShelfTags.bas) as of commit `02bfbe1` (2064 lines, one module).
Goal: list changes that make the macro faster, smaller, and easier to maintain **without changing its output** (same tags, same positions, same photos, same files, same message box). Items that *would* change behavior are kept apart in the last section so they can be decided on their own.

Acceptance check for every refactor below: run `GenerateShelfTags` on `example.xlsx` before and after, and compare — 81 tags (39 frente / 42 verso), same photo placed/missed counts, same warning list, and visually identical `example-frente.cdr` / `example-verso.cdr`.

---

## 1. Overview of the current structure

| Area | Lines | Notes |
| --- | --- | --- |
| Constants + module state | 8–66 | Geometry in inches with mm in comments; 9 module-level variables. |
| Entry point `GenerateShelfTags` | 68–146 | Linear pipeline with `mStep` breadcrumbs and one `Fail` handler. |
| Excel reading (unzip + MSXML) | 177–466 | Works without Excel COM, as required. |
| Dead clone-era helpers | 468–513, 1794–1843 | Not called by anything (see §2). |
| Layout `FillDocument` | 527–659 | Flow layout, departments, page breaks, photo block. |
| Photo index + matching | 687–1418 | ~730 lines, the largest and hottest part. |
| Drawing (bar, texts, photo, group) | 1420–1763 | Direct drawing, no template. |
| Word wrap, price split, utils, summary | 1845–2064 | Small pure functions. |

The overall design is sound: pure helpers are separated from CorelDRAW calls, errors carry a step name, and visual constants are at the top. Most improvement potential is in (a) dead code, (b) duplicated loops, and (c) performance of photo matching, which now runs against a folder with **~10,000 PNGs**.

---

## 2. Dead code (safe to delete)

None of these are reachable from `GenerateShelfTags` or `DumpTagChildNames`:

| Symbol | Line | Why it exists |
| --- | --- | --- |
| `ResolveTemplatePath` | 468 | Clone-from-`tags.cdr` approach (abandoned). |
| `FindOpenDocument` | 505 | Same. |
| `FindChildNamed` | 1794 | Same. |
| `TagVariantName` | 1834 | Same (`tag-1/2/3` variants). |
| `CellText` | 420 | Left over from Excel COM reading. |
| `FileExists` | 2019 | Only used by `ResolveTemplatePath`. |
| `mMissingChildLogged` | 59, 81 | Written, never read. |
| `PAD_TOP_IN` | 19 | Declared, never used. |

Keep `FindOnPage`, `FindNamedIn`, `CollectChildNames` — they serve the public `DumpTagChildNames`. (Consider whether `DumpTagChildNames` itself is still useful now that `tags.cdr` is not read at runtime; deleting it is a UI change, so it is listed in §7.)

Impact: ~100 lines less, and the AGENTS.md note about "older helpers remain" can be removed.

---

## 3. Duplication and simplification

### 3.1 Page break block repeated in `FillDocument`
Lines 581–589 and 621–629 are the same 7 lines (add page, re-activate, re-read size, reset `rowTop`, `x`, `rowMaxH`). Extract:

```vba
Private Sub StartNewPage(destDoc As Document, ByRef pageW As Double, ByRef pageH As Double, _
                         ByRef x As Double, ByRef rowTop As Double, ByRef rowMaxH As Double)
```

### 3.2 Tag envelope math computed twice
`TagOuterWidthIn` (672) and the top of `DrawShelfTag` (1579–1585) both compute `descLeft` / `envLeft` from the bar width. One helper returning `envLeft` (and the width) keeps layout and drawing from drifting apart if `DESC_W_IN` or bar widths change.

### 3.3 "Leading digits" loop written six times
`IsAllDigits`, `IsSizeToken`, `SizeNumberOf`, `FoldUnitToken` (numPart), `StripPhotoJunk` (allDigits), `StripLeadingDatePrefix` (three times inside) all scan characters `"0".."9"`. One helper:

```vba
' Returns how many consecutive ASCII digits start at position i.
Private Function DigitRun(ByVal s As String, ByVal i As Long) As Long
```

…shrinks `StripLeadingDatePrefix` from ~78 to ~30 lines and makes `IsSizeToken`/`SizeNumberOf` one-liners.

### 3.4 Unit vocabulary in two places
`FoldUnitToken` (1157–1159) repeats the unit spellings already in `CanonicalUnit`. Replace the first three `If`s with `If CanonicalUnit(tok) <> "" And CanonicalUnit(tok) <> "kg" Then Exit Function` (kg keeps its own branch). Output is identical; adding a unit spelling then needs one edit, not two.

### 3.5 `CellFromRow` identical branches
The `t = "str"` branch (389) and the `Else` branch (392) do the same thing; merge them.

### 3.6 Two dictionaries for one index
`mPhotoIndex` (key → path) and `mPhotoKeyIx` (key → array index) are always updated together. Keep one dictionary `key → index` and read `.Path` from `mPhotos(ix)`. `LookupOneProduct` and `IndexPngFolder` both get shorter; `mPhotoIndex Is Nothing` checks can become `mPhotoCount = 0`-style checks or stay on the single dictionary.

### 3.7 Four bounds getters
`ShapeLeft/Right/Top/Bottom` each open their own `On Error Resume Next`. Fine as is, but a single `GetBounds shp, l, r, t, b` (using `shp.GetBoundingBox`) halves the COM calls in `PlaceDescriptionLine`, `PlaceProductPhoto` and price/cents placement, where left+right or top+bottom are always read together.

### 3.8 Misleading names
- `DeleteFolder(path)` deletes the **parent** of `path` (313). Rename to `DeleteUnzipRoot` or pass the root explicitly.
- `IsHeaderRow` takes `colA` but never uses it.
- `bText` is always equal to `colB` in `ReadProductsFromXlsx`; one variable is enough.
- Step `"optimization"` actually *turns optimization off* (111). A comment explaining why (see §4.4) would avoid someone "fixing" it.

---

## 4. Performance (same output, less time)

The photo folder currently holds ~10k PNGs, so these matter more than everything else.

### 4.1 Containment search re-splits the product on every photo
`LookupByContainment` loops all photos (867). For each one it calls `ExcelTokensContained`, `CountExtraPhotoTokens`, `CountMissingOptionalTokens`, and each of those does `Split(excelBlob)` again and re-classifies every token (`IsRequiredExcelToken`, `IsStopword`, …).
For 81 products × 10k photos that is ~2–3 million `Split` calls with identical input.

Precompute once per lookup:
- `required()` — array of required Excel tokens,
- `optional()` — array of optional Excel tokens,

and pass them in. The per-photo work becomes a few `InStr` calls. Also check the cheap `ExcelTokensContained` first (already done) and return early as soon as the first required token is missing (already done) — keep that order.

### 4.2 Precompute "extra-token" data per photo at index time
`CountExtraPhotoTokens` re-splits the **photo** blob each time it is a candidate. Store, in `PhotoRec`, a blob of only the photo's *significant* tokens (non-stopword, non-promo, non-optional) when indexing. Then "extra" = count of those not found in the Excel blob — one split per photo for the whole run instead of per product.

### 4.3 Shared strings stored in a `Collection`
`LoadSharedStrings` builds a `Collection` and `CellFromRow` reads `strings(idx)`. Indexed access on a VBA `Collection` walks the list (O(n)). Use a `String()` array (`ReDim` to `nodes.Length`) — same values, O(1) access. Also `CellFromRow` is called three times per row, each running `SelectNodes("m:c")`; reading the row's cells once into A/B/C is cheaper.

### 4.4 Redundant COM calls per tag
`DrawShelfTag` and `PlaceProductPhoto` call `destDoc.Activate` and `destDoc.Unit = cdrInch` on every tag, although `FillDocument` already did that and nothing in between changes them. Remove them inside the per-tag functions (keep them in `FillDocument` and after `AddLetterPage`).

`Application.Optimization` is set to **False** during the run (111). Turning it **True** (plus `ActiveWindow.Refresh` at the end) is the usual big speed-up in CorelDRAW VBA, *but* `ActiveShape` after `Import` and `ActiveSelection.Group` can behave differently under optimization. Treat this as an experiment: try it, diff the output, keep it only if identical.

### 4.5 Grouping through the selection
`GroupParts` and `GroupPhotoAndTag` build a selection (`CreateSelection` / `AddToSelection`) and group `ActiveSelection`. A `ShapeRange` (`CreateShapeRange`, `.Add`, `.Group`) avoids selection redraws and the dependency on which document is active. Same result; verify once in CorelDRAW 2024 given the history of `0x80004005` with selection-based APIs.

### 4.6 Character-by-character string building
`CleanMatchText` and `StripControlAndBom` concatenate one character at a time, for every one of the 10k filenames. Fine for short strings, but a single `Replace` pass for the forbidden characters (`\ : * ? " < > |`) plus a lookup-table fold for accents (or `Mid$` assignment into a pre-sized buffer) is noticeably faster on large folders.

### 4.7 Index cost per run
`IndexPngFolder` calls `FileDateTime` and the full normalization for every PNG on every run. If indexing becomes the bottleneck after 4.1–4.6, cache the index (stem, key, blobs, stamp) in a small text file in the photo folder and rebuild only entries whose timestamp changed. This adds a file, so it is optional.

---

## 5. Robustness (no change on the success path)

### 5.1 Unzip race: `sharedStrings.xml` may not be there yet
`UnzipXlsx` waits until `sheet1.xml` exists (289), but `Shell.Application.CopyHere` is asynchronous and extracts files in archive order. If `sharedStrings.xml` lands after `sheet1.xml`, `LoadSharedStrings` silently returns an empty list (327) and every text cell reads as `""` → "No product rows found" or missing departments, intermittently. The file may also exist but still be partially written.
Fix: wait for **both** files (sharedStrings only if `[Content_Types].xml` lists it, or simply wait for the extracted item count to match `Namespace(zip).Items.Count`), and for their size to stop changing.

### 5.2 Error handler does not restore state
`Fail` sets `Application.Optimization = False` instead of `optPrev` (142), and the temp folder is not cleaned when reading fails after unzip. Restore `optPrev` and call the cleanup from `Fail` too.

### 5.3 `SaveCdr` deletes the old file before saving
`Kill path` then `doc.SaveAs path` (2031–2034): if `SaveAs` fails (file open elsewhere, disk full), last week's output is already gone. Save to `path & ".tmp"`, then delete + rename. Result is the same file.

### 5.4 Broad `On Error Resume Next` in `DrawPriceBar`
The whole path construction runs under `Resume Next` (1515–1547); a failing segment yields a broken shape silently. Check `Err.Number` after `CreateSubPath`'s segments and return `Nothing` on error, so the existing "draw failed" warning fires instead of a malformed bar.

### 5.5 Non-ASCII literal in source
`"OFERTAS VÁLIDAS"` in `IsPromoRow` is stored as **UTF-8** (`C3 81`) in the `.bas`, but the VBA editor imports files as ANSI. The literal therefore becomes `"OFERTAS VÃ" & Chr(129) & "LIDAS"` and **never matches**; only the unaccented `"OFERTAS VALIDAS"` check works today. Writing it as `"OFERTAS V" & ChrW(193) & "LIDAS"` would make that branch start matching, so it is a (small) behavior change — such rows are usually caught anyway by `WHATSAPP` / `RECEBA` / length > 40.

### 5.6 Magic numbers inside procedures
Move to constants at the top (values unchanged): separator height `0.35` (561), separator baseline offset `0.28` (1749), separator font `"Arial"` / `14` (1751–1752), bar color CMYK `0,100,100,0` (1550), description black `0,0,0,100`, unzip timeout `20` s, warnings shown in the box `8`, initial photo array size `256`, custom error number `513`.

---

## 6. Readability / maintainability

- **Geometry constants as mm expressions.** VBA allows `Private Const BAR_W_1_IN As Double = 20 / 25.4`. This reads like the spec — but only do it where the result is bit-identical. Some current values are *not* what the comments say: `TAG_H_IN` = 23.436 mm (comment: 23.45), `BAR_H_IN` = 12.276 mm (comment: 12.28), and `TAG_H_IN` is 0.01 mm smaller than `PAD_TOP + BAR_H + GAP + DESC_H`. To stay behavior-neutral, keep the exact current numbers (e.g. `23.436 / 25.4`) and fix the comments.
- **Product record.** Products are `Collection`s with string keys (`"Dept"`, `"Name"`, …) read with `CStr(item("…"))`. Typos fail only at runtime. Options within a single module: `Private Const K_NAME = "Name"` etc., or a `Private Type ProductRec` stored in a dynamic array instead of a `Collection`. A class module would be cleaner but adds a second file to import.
- **Split the module by section headers** (`' ===== Excel =====`, `' ===== Photos =====`, …) or into 3–4 `.bas` files (Excel, Photos, Drawing, Main). Separate files add import steps for the operator, so section headers are the low-cost version.
- **Stale references.** Line 6 points to `tags-cdr-analysis.md` (deleted in `aff27ef`). AGENTS.md links `supermarket-tags.md`, which is not in the folder; the Excel rules now live in `xlsx-structure.md`.
- **`mStep` built for every product**, including those on the other side (564). Move the assignment below the side check — fewer string allocations, and the step text on error is the same for tags actually being drawn.

---

## 7. Changes that WOULD alter behavior (decide separately)

Listed so they are not mixed into a "no behavior change" refactor:

| Item | Current behavior | Possible change |
| --- | --- | --- |
| `TryPrice` accepts `"-"`, `"."`, `"-."` | Returns True with price 0 → a `0,00` tag | Require at least one digit; warn. |
| `NormalizeSpaces` | Only collapses ASCII spaces | Also tabs / NBSP (`ChrW(160)`), common in pasted Excel text. |
| First worksheet | Always reads `sheet1.xml` | Resolve the first sheet via `workbook.xml` + rels (sheet order ≠ file name if sheets were reordered). |
| `SplitPrice` overflow | Prices ≥ ~21 million raise error 6 (Long) | Irrelevant in practice; would be skipped by the 4-digit rule if computed with `Double`. |
| Summary label | "Skipped (4+ digits or missing variant)" — "missing variant" is clone-era | Say "4+ digits or draw failed". |
| Warnings | Only first 8 shown | Also write all warnings to `<stem>-warnings.txt` next to the outputs. |
| Header detection | `"PRECO"` never matches `"PREÇO"`; header is caught by column C instead | Fold accents before comparing. |
| `DumpTagChildNames` | Public macro tied to `tags.cdr` | Remove if no longer used. |

---

## 8. Suggested order

1. ✅ **Done — §2 dead code + §6 stale references** — zero risk, immediate clarity. (Also corrected the `TAG_H_IN` / `BAR_H_IN` mm comments.)
2. ✅ **Done — §5.1 unzip race, §5.2, §5.3** — prevents intermittent failures. Validated in CorelDRAW (same output as before).
3. ✅ **Done — §4.1 + §4.2 + §4.3** — largest speed gain, pure VBA, easy to diff. `LookupByContainment` classifies Excel tokens once (`SplitExcelTokens`); each `PhotoRec` stores its significant tokens (`SigBlob`) at index time; shared strings are a `String()` array; `ReadRowABC` reads A/B/C in one pass. Validated in CorelDRAW (same output as before).
4. ✅ **Done — §3 duplication** — smaller, more readable code. `StartNewPage`, `TagEnvelopeLeftIn`, `DigitRun` / `SkipSpaces` (date prefix, junk suffix, unit tokens), unit words via `CanonicalUnit`, one photo dictionary (key → `mPhotos` index), `IsHeaderRow` without `colA`, no `bText`, comment on why Optimization stays off. §3.5 was already covered by `CellValue` in step 3. §3.7 (`GetBoundingBox`) skipped: it changes which CorelDRAW API reads the bounds, so it belongs with step 5. Old vs new `StripLeadingDatePrefix` / `FoldUnitToken` compared in Python on all ~10k photo stems: identical for lowercase input (the only input they receive). Validated in CorelDRAW (same output as before).
5. ✅ **Applied — §4.4 / §4.5 Optimization and ShapeRange** — measure in CorelDRAW, keep only if output is identical. Per-tag `Activate` / `Unit` calls removed from `DrawShelfTag`, `PlaceProductPhoto`, `PlaceSeparator`. `GroupViaRange` groups through `Application.CreateShapeRange` and falls back to the old selection path on error. `Application.Optimization = USE_OPTIMIZATION` during drawing, then `RefreshScreen`. Two constants at the top (`USE_OPTIMIZATION`, `USE_SHAPERANGE_GROUP`) switch back to the previous behavior. Per-phase timing is written to the VBA Immediate window (`Debug.Print`); the operator message box is unchanged. §3.7 (`GetBoundingBox`) intentionally not done: it saves only ~10 COM calls per tag and changes which API measures text/bitmap bounds. Validated in CorelDRAW (same output as before).

After each step: re-import `GenerateShelfTags.bas` into the GMS, run on `example.xlsx`, and compare counts, warnings, and the two `.cdr` files with the previous run.
