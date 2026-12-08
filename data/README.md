# Data

[← Back to README](../README.md)

The three files the report refreshes from. Everything here is safe to publish: PO numbers are masked, and the map that links them to real numbers is kept private.

| File | What it is | Grain | Used by |
|---|---|---|---|
| [`SEWING_REPORT.xlsx`](SEWING_REPORT.xlsx) | **Masked copy** of the factory's sewing report. Every PO number, PR number and PO reference in remarks is replaced with a consistent fake number (470…). Brands, styles, quantities and dates are unchanged, so all totals match the original | Sheets `DATA` (daily sewing output), `Order sheet` and `Base (2)` | `srcBook` and the fact queries in [`01_PowerQuery.m`](../source/01_PowerQuery.m) |
| [`Colour_Map.csv`](Colour_Map.csv) | Maintained mapping from raw colour text to a standard colour name. 113 raw values: 86 already standard, the rest fixed for spelling, spaces or code format. 9 are flagged in `Needs_Verify` for a planner to confirm | One row per raw colour | Query `MapColour` |
| [`PO_Map.csv`](PO_Map.csv) | Identity map (masked → masked, 1,574 POs) so the project refreshes as-is | One row per PO | `fnMaskPO` / `fnMaskText` on load; maintained by [`update_po_map.py`](../source/update_po_map.py) |

## Colour map columns

| Column | Meaning |
|---|---|
| `Raw_Colour` | Colour text as typed in the sewing report |
| `Std_Colour` | Standard name the report uses |
| `Rule` | Why it changed: `as-is`, `spelling`, `trim/space`, `SDP code format` |
| `Needs_Verify` | Marked when the mapping is a judgement call that a planner should confirm |
| `Rows`, `Qty` | How many report rows and pieces carry this raw value, to show what each fix affects |

A colour that is not in the map is not dropped: it passes through unchanged and is counted in the report's data-quality log (`DQ_Log`), so the map can be extended. See [data-quality checks](../docs/data-quality-checks.md).

## Using your own report

Point the `pFilePath` parameter at your workbook and keep `Colour_Map.csv` and `PO_Map.csv` in the same folder. The real `PO_Map.csv` (real → masked) must never be committed.
