# ExcelToKML optimized macros

The Basic macro code was refactored and optimized in both files:

- `ExcelToKML.xlsm` — Microsoft Excel macro-enabled workbook.
- `CalcToKML.ods`   — LibreOffice Calc document.

## Changes

1. Added `Exit Sub` after invalid latitude validation.
2. Replaced fixed `ToXML(128)` group limit with dynamic arrays.
3. Replaced internal `<` / `>` string parsing with direct KML placemark generation.
4. Added XML escaping for all text fields, not only description:
   - `&`
   - `<`
   - `>`
   - `"`
   - `'`
5. Replaced broad `On Error Resume Next` with local `On Error GoTo SaveError` handling.
6. Replaced unsafe `End` with `Exit Sub`.
7. Replaced ambiguous `Integer` declarations with explicit `Long` / `Double` where appropriate.
8. Normalized decimal numbers for KML output.
9. Kept the existing worksheet interface:
   - sheet: `kml`
   - output file: `G1`
   - root KML folder name: `G2`
   - input range: `C5:L100000`
10. Added `Module1_optimized.bas` as a plain-text copy of the updated macro source.

## Notes

The workbook/document layout and user workflow were preserved. Only the macro code was changed.
