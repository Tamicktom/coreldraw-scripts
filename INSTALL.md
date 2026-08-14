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
3. The macro creates two new Letter documents and **draws** each tag (red price bar, R$, integer, cents, description lines).
4. It saves `example-frente.cdr` and `example-verso.cdr` next to the workbook.
5. A message box reports tag counts.

Copy department groups from those files into the live layout by hand. Print grid and cut marks are out of scope for this version.

The drawn look is close to `tags.cdr` (not pixel-perfect). Fonts, sizes, and red can be tweaked in the constants / `DrawShelfTag`.

## Requirements

- CorelDRAW 2024 (VBA enabled)
