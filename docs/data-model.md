# Data model

[← Back to README](../README.md)

A star schema built in Power Query (`source/01_PowerQuery.m`) and stored as TMDL in `Sewing.SemanticModel/definition`. A readable copy of every measure is in `source/02_DAX_Measures.dax`.

## Tables loaded to the model

| Table | Grain | Built from | Purpose |
|---|---|---|---|
| `FactSewing` | Date × Line × PO × Style × Colour | `DATA` sheet | Daily line-wise sewing output |
| `DimPO` | PO × Group | `Order sheet` | PO master: order quantity and ex-factory date. A PO repeated across groups (e.g. KT10 top / bottom) is keyed `PO\|Group` |
| `FactPlan` | POKey × Date | Derived | Sewing plan: order quantity spread evenly Mon–Sat from the PO's first sewing day to its ex-factory date |
| `FactPOStatus` | PO | `Base (2)` sheet | PO lifecycle: scheduled, cut, stitch, GRN, in-transit, RFD, RFI and pending quantities |
| `DimDate` | Date | Generated | Calendar, marked as the date table |
| `DimLine` | Line | Distinct lines in `FactSewing` | Line labels (L01…) and the 4 × 7 grid position used by the line-load tiles |
| `MapColour` | Raw colour | `Colour_Map.csv` | Raw → standard colour names |
| `Assets` | Image × chunk | `assets/` folder | Images as base64 data URIs, split into 30,000-character chunks because Power BI truncates a text cell at 32,766 characters |
| `GarmentGeo` | Garment | Static table | Where each of the 8 garments hangs on the rack picture (1536 × 1024 coordinate space) |
| `DQ_Log` | Check | Derived | One row per data-quality check (see [data-quality checks](data-quality-checks.md)) |

Connection-only queries: `pFilePath`, `pAssetFolder`, `srcBook` and `fnPromoteAt` (finds the header row by a known header text, so the query survives rows or columns being inserted above it).

## Relationships

All single-direction, one-to-many:

| From | To | Note |
|---|---|---|
| `DimDate[Date]` | `FactSewing[Date]` | |
| `DimLine[Line]` | `FactSewing[Line]` | |
| `DimPO[POKey]` | `FactSewing[POKey]` | |
| `DimDate[Date]` | `DimPO[ExFactory]` | Inactive; used through `USERELATIONSHIP` |

`FactPOStatus` has no relationship. It is reconciled to POs with `TREATAS`.

## Measure groups

| Group | Examples |
|---|---|
| Output | Sewn Qty, Production Days, Avg Daily Output, Line Utilisation %, Changeover % |
| PO progress | Order Qty, Cum Sewn Qty, PO Completion %, Sewing Balance Qty, PO Status RAG |
| Ex-factory risk | Qty Sewn After Ex-Factory, Late Sewing %, POs Due in Window with Balance |
| PO lifecycle | Base Cut Qty, Base Stitch Qty, Base GRN Qty, Sewn vs Base Stitch Gap |
| Data quality | DQ Qty Mismatch Rows, DQ Orphan POs |
| As-of | As Of Date, As Of Label and the @AsOf measures behind the KPI tiles and S-curve |
