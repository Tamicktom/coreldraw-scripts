# Install shelf-tag macros (CorelDRAW 2024)

The generator is a VBA module. It reads the weekly `.xlsx` as Open XML (no Excel automation), so Excel does **not** need to be installed and you do **not** add an Excel type-library reference.

## Files

| File | Role |
| --- | --- |
| `GenerateShelfTags.bas` | Macro: `GenerateShelfTags` (optional `DumpTagChildNames`) |
| `example.xlsx` | Sample weekly list (same 3 columns every week) |
| `tags.cdr` | Original visual reference only — **not used** by the generator |

## Import into a GMS

1. Open CorelDRAW 2024.
2. Open the VBA editor: **Alt+F11**, or **Tools > Macros > Macro Manager** (Portuguese UI: **Ferramentas > Macros**).
3. In the VBA editor: **File > Import File...** and choose `C:\scripts\GenerateShelfTags.bas`.
4. Import into an existing project (**GlobalMacros**) or a new GMS (for example `ShelfTags.gms`).
5. Save the GMS. User macros usually live in:

`%AppData%\Corel\CorelDRAW Graphics Suite 2024\Draw\GMS`

6. If the macros do not appear in the list, close and reopen CorelDRAW.

After updating `GenerateShelfTags.bas`, import it again (or paste over the old module) so CorelDRAW is not running the previous copy.

## Run

1. **Tools > Macros > Run** (or Macro Manager) and run **GenerateShelfTags**.
2. Pick the weekly `.xlsx`.
3. The macro creates two new Letter documents and **draws** each tag (red price bar, integer, cents, description lines — matching `tags.cdr`: Calibri Bold, no `R$`, no underlines). If `PHOTO_FOLDER` is set, it looks for a `.png` whose name matches the product description: exact match after normalize (lowercase, accents, spaces, units), then a token-containment fallback. Date prefixes such as `16-1` or `24-7-2026-` are stripped from **photo** filenames only. If several files still match, the one with the newest last-write date is used. A match is imported **above** the tag, longest side 30 mm, grouped with the tag.
4. It saves `example-frente.cdr` and `example-verso.cdr` next to the workbook.
5. A message box reports tag counts and how many photos were placed or missed.

Copy department groups from those files into the live layout by hand. Print grid and cut marks are out of scope for this version.

Set `PHOTO_FOLDER` at the top of `GenerateShelfTags.bas` to the folder that holds product PNGs (empty string skips photos). Fonts, sizes, bar widths, and photo scale live in the constants at the top of `GenerateShelfTags.bas` / `DrawShelfTag`. After changing the `.bas`, re-import it into the GMS.

## Requirements

- CorelDRAW 2024 (VBA enabled)
