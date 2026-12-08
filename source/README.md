# Source

[← Back to README](../README.md)

Readable copies of the report's logic, for review and reuse without opening Power BI. The project itself (`Sewing Floor.pbip`) holds the same logic in TMDL and PBIR form; these files are the plain-text versions.

| File | What it is |
|---|---|
| [`01_PowerQuery.m`](01_PowerQuery.m) | Every Power Query (M) query, one block each, in the order to create them |
| [`02_DAX_Measures.dax`](02_DAX_Measures.dax) | Relationships, model settings and every DAX measure |
| [`03_Theme_SewingWardrobe.json`](03_Theme_SewingWardrobe.json) | Report theme (colours, fonts, visual defaults) |
| [`update_po_map.py`](update_po_map.py) | Adds new POs to `data/PO_Map.csv` with fresh masked numbers, keeping existing ones stable |
| [`requirements.txt`](requirements.txt) | Python package for the script (`openpyxl`) |

## Queries in `01_PowerQuery.m`

| Query | Loaded? | Grain / role |
|---|---|---|
| `pFilePath`, `pAssetFolder` | Connection only | Parameters: workbook path, image folder |
| `srcBook`, `fnPromoteAt` | Connection only | Opens the workbook; finds each sheet's header row by a known header text |
| `MapPO`, `fnMaskPO`, `fnMaskText` | Connection only | Masks PO numbers on load, so real numbers never reach the model |
| `FactSewing` | Yes | Daily sewing output: Date × Line × PO × Style × Colour |
| `DimPO` | Yes | PO master from `Order sheet`: PO × Group |
| `FactPOStatus` | Yes | PO lifecycle from `Base (2)`: Cut / Stitch / GRN / Pending |
| `FactPlan` | Yes | Derived sewing plan: PO × Date |
| `DimDate`, `DimLine` | Yes | Calendar and sewing lines |
| `MapColour` | Yes | Raw → standard colour, from `data/Colour_Map.csv` |
| `Assets`, `GarmentGeo` | Yes | Images as base64 chunks; where each garment hangs in the rack picture |
| `DQ_Log` | Yes | One row per data-quality issue type, shown on the report |

## Rebuilding from these files

1. In Power BI Desktop, create each query as *Blank Query → Advanced Editor*, named exactly as its header line in `01_PowerQuery.m`, and set `pFilePath` to your copy of `data/SEWING_REPORT.xlsx`.
2. Create the relationships and measures listed in `02_DAX_Measures.dax` (measures live in an empty `_Measures` table).
3. Import `03_Theme_SewingWardrobe.json` under *View → Themes → Browse for themes*.

Or open `Sewing Floor.pbip` directly, which already contains all three.

## Updating the PO map

```bash
pip install -r requirements.txt
python update_po_map.py        # run from this source/ folder
```

The script looks for real PO numbers (10 digits starting with 45) in the workbook. On the masked copy in this repo it finds none, so the identity map stays as it is. Keep the real `PO_Map.csv` private.
