# AGENTS.md

This folder is a **supermarket shelf-tag generator** for CorelDRAW 2024. A VBA macro reads a weekly 3-column Excel list and draws price tags into two new `.cdr` files (`frente` / `verso`), grouped by department.

The operator copies those groups by hand into the live print layout. Print grid, cut marks, and dropping tags into the production file are out of scope.

Weekly Excel layout and row rules: [`xlsx-structure.md`](xlsx-structure.md). Refactor backlog: [`script-analysis.md`](script-analysis.md). How to import and run the macro: [`INSTALL.md`](INSTALL.md).

## Files

| Path | Role |
| --- | --- |
| [`GenerateShelfTags.bas`](GenerateShelfTags.bas) | Only source of the macro. Import into a CorelDRAW GMS after every change. |
| [`xlsx-structure.md`](xlsx-structure.md) | Excel spec. Prefer this over inventing new Excel/tag rules. |
| [`script-analysis.md`](script-analysis.md) | Code review and behavior-preserving improvement backlog. |
| [`INSTALL.md`](INSTALL.md) | Operator steps: import GMS, run `GenerateShelfTags`. |
| `tags.cdr` | Original visual reference. **Not used at runtime.** |
| `example.xlsx` | Sample weekly workbook (gitignored). Columns A/B/C, sheet 1. |
| `example-frente.cdr` / `example-verso.cdr` | Last generated output (gitignored). |

There is no package manager, no tests, and no git hooks. The host is CorelDRAW VBA, not this workspace’s shell.

## How the macro is organized

All logic lives in one VBA module (`Attribute VB_Name = "GenerateShelfTags"`).

1. **`GenerateShelfTags`** — entry point: pick `.xlsx`, parse products, create two Letter documents, save `*-frente.cdr` and `*-verso.cdr` beside the workbook.
2. **Excel (no Excel COM)** — unzip the `.xlsx` with `Shell.Application`, parse `sharedStrings.xml` + `sheet1.xml` with MSXML. Do **not** use `Excel.Application` (ActiveX 429 from CorelDRAW).
3. **Row classification** — product = name in A and numeric price in B; department = text in A and empty B (trim whitespace); skip header / promo (WhatsApp, long legal copy).
4. **`FillDocument`** — one pass per side (`FRENTE` / `VERSO`), department separators, flow L→R then T→B, new page when needed.
5. **`DrawShelfTag`** — draws a tag from `tags.cdr` measurements: red closed curve with left pointer (master path scaled onto the 1/2/3-digit bar box), white Calibri Bold integer + `,cc` (no `R$`), three centered description lines with no underlines. Overall height is fixed; width is `max(bar, description)`. Data is written at draw time; there is no clone/fill of `tags.cdr`. Optional product `.png` files from `PHOTO_FOLDER` are matched to the Excel name: exact key first (accents folded, units like `500 GR`/`500g`, campaign date and export junk stripped on the **photo** stem only), then token containment of required Excel words. Brand tokens must be present; disagreeing pack sizes warn and skip. Among valid hits, the newer file (`FileDateTime` last-write, if available) wins over an older one. `OU` rows try each side and use the first art. Photos are scaled so the longest side is 30 mm, placed above the tag, and grouped with it.
6. **`SplitDescription` / `SplitPrice`** — word wrap: 2 lines if both fit ~12–16 characters (~24 mm name block); else 3 lines (even if a line exceeds 16). Price rounded to 2 decimals, cents always two digits.

Public extras: `DumpTagChildNames` (inspect named shapes in the active document; uses `FindOnPage` / `FindNamedIn` / `CollectChildNames`). The clone-era helpers were removed.

Robustness notes: `UnzipXlsx` waits for `sheet1.xml` and (when present in the archive) `sharedStrings.xml` until their size is stable. `Fail` restores `Application.Optimization` and deletes the temp unzip folder. `SaveCdr` moves the old output to `*.cdr.bak` and only deletes it after `SaveAs` succeeds.

## Conventions for changes

- Comments, identifiers, and new docs: **English**. Operator-facing CorelDRAW UI may be Portuguese (Brazil).
- After editing `GenerateShelfTags.bas`, tell the user to **re-import** the file into the GMS. CorelDRAW keeps the previous copy until import.
- Do not paste leftover statements after `End Sub` / `End Function` (VBA compile error).
- Prefer `Dim` at the start of a procedure. CorelDRAW `Document.Close` takes **no** arguments; set `Dirty = False` first if needed.
- `Fill.ApplyUniformFill` requires a `Color`. Build it with `MakeCmyk` (`Color.CMYKAssign`).
- On `On Error Resume Next` blocks, `Err.Clear` before `On Error GoTo 0` so errors do not leak to the caller. Capture `Err.Number` / `Err.Description` **before** cleanup in `Fail`.
- Use `Val` (dot decimal) for Open XML numbers; do not use locale `CDbl` / `IsNumeric` for prices.
- Visual tweaks (red, bar width, fonts, gaps): constants at the top of the `.bas` and `DrawShelfTag`. Do not go back to Copy/Paste/Duplicate from `tags.cdr` unless explicitly requested — that path hit `Shape` / `0x80004005` in CorelDRAW 2024.

## Expected sample result

With `example.xlsx`: **81 tags**, **39 frente**, **42 verso**, prices 1–2 integer digits. Success is a message box plus the two `.cdr` files next to the workbook.

## Out of scope (v1)

Print sheet grid, crop marks, font shrink for long names, 4-digit prices (skip + warn), placing tags into the production CDR automatically, Levenshtein / typo-style fuzzy photo matching.
