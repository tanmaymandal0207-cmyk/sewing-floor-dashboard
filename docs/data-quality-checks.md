# Data-quality checks

[← Back to README](../README.md)

The `DQ_Log` query (`source/01_PowerQuery.m`) counts each known issue in the source workbook on every refresh. Issues are logged, not silently fixed, so the numbers on the dashboard can always be traced back to the report.

| Sheet | Check | How it is handled |
|---|---|---|
| Order sheet | PO = 'TBA' | Excluded from `DimPO` |
| Order sheet | PO repeated across groups (KT10 top / bottom) | Keyed as `PO\|Group` |
| DATA | PO \| Group in production but not in the Order sheet (orphan) | Kept and flagged (`IsOrphan`), counted by `[DQ Orphan POs]` |
| DATA | QTY. ≠ Shift A + Shift B | Flagged per row (`DQ_QtyMismatch`), counted by `[DQ Qty Mismatch Rows]` |
| DATA | Colour values not in `MapColour` | Pass through unmapped; add them to `Colour_Map.csv` |
| DATA | Raw colour variants → standard colours | Reported as *raw count → standard count* |
| DATA | PR NO populated | Reported only; the column is used inconsistently (line numbers, POs, 'M3') |

## Open rule to agree with planning

Ex-factory in the model comes from the Order sheet (delivery date − 15 days), while the DATA sheet uses delivery date − 10 days. The dashboard follows the Order sheet until one rule is agreed (see the note above `[Qty Sewn After Ex-Factory]` in `source/02_DAX_Measures.dax`).
