<p align="center">
  <img src="docs/banner.svg" alt="Sewing Floor Dashboard" width="100%">
</p>

<p align="center">
  <img alt="Power BI" src="https://img.shields.io/badge/Power%20BI-PBIP%20%C2%B7%20TMDL-F2C811?logo=powerbi&logoColor=black">
  <img alt="Power Query" src="https://img.shields.io/badge/Power%20Query-M-3B5573">
  <img alt="DAX" src="https://img.shields.io/badge/DAX-HTML%20%2F%20SVG%20visuals-3B5573">
  <img alt="Layouts" src="https://img.shields.io/badge/Layouts-desktop%20%2B%20phone-DCE6F2?labelColor=17283B">
  <img alt="Data" src="https://img.shields.io/badge/Data-masked-DCE6F2?labelColor=17283B">
</p>

<p align="center">
  <a href="#features">Features</a> ·
  <a href="#how-its-built">How it's built</a> ·
  <a href="#data--privacy">Data & privacy</a> ·
  <a href="#open-it-yourself">Open it</a> ·
  <a href="#repository-layout">Layout</a> ·
  <a href="#assumptions--limits">Assumptions</a>
</p>

# Sewing Floor Dashboard

A one-page Power BI dashboard for a garment unit's sewing floor. It answers four questions a production meeting asks every morning:

- **Are we on plan?** Order completion, sewn vs plan, and how much sewing ran past ex-factory.
- **Which garments are behind?** A rack picture where each garment fills up as its sewing completes.
- **Where is the load sitting?** A line-by-line tile grid for the selected day.
- **What is the trend?** A cumulative completion-vs-plan S-curve up to any chosen date.

Built from a daily sewing report (≈6,700 transaction rows, 1,500+ POs, 8 garment types, 28 lines). The data in this repo is a **masked copy** (see [Data & privacy](#data--privacy)).

![Dashboard](docs/dashboard.png)

| One garment selected | Phone layout |
|---|---|
| ![Trunk selected](docs/garment-selected.png) | <img src="docs/mobile.png" alt="Mobile layout" width="260"> |

## Features

| Area | What it does |
|---|---|
| **Header & chips** | Title with "as of" date and live count of POs in production; button-slicer chips for the 8 garment types |
| **KPI tiles** | Completion %, sewn vs plan (pts), pieces sewn, late sewing % — rounded, responsive HTML tiles |
| **Rack picture** | SVG/HTML visual: every garment fills bottom-up to its completion; clicking one floats it out of the rack with its own numbers |
| **S-curve** | Cumulative sewn vs derived plan, drawn as SVG from DAX, with separate desktop and phone layouts |
| **Line load** | Tile grid of all sewing lines for the as-of day (7×4 desktop, 4-column phone) |
| **Register** | One expandable matrix that merges the garment register and the style register — garment rows with thumbnails, styles underneath, gap and balance columns |
| **Detail card** | Top-10 open POs for the current selection |
| **As-of slider** | "Before" date slicer with a slider; every visual recalculates to that date |
| **Mobile layout** | Dedicated phone canvas; HTML visuals switch layout with CSS media queries on their own width |

## How it's built

**Power Query (M)**: `source/01_PowerQuery.m`
- Reads the report sheet, standardises line names, garment and colour names (`Colour_Map.csv`), and dates.
- Builds `FactSewing`, `DimPO`, `DimLine`, `DimDate`, `FactPOStatus` and a `DQ_Log` exceptions table.
- Masks PO numbers on load (`fnMaskPO` / `fnMaskText` with `PO_Map.csv`), so real numbers never reach the model. Any PO missing from the map still gets masked (prefix 49) and is flagged in `DQ_Log`.

**Model & DAX**: TMDL in `Sewing.SemanticModel/definition`, readable snapshot in `source/02_DAX_Measures.dax`
- A star schema with single-direction relationships. Ex-factory uses an inactive date relationship via `USERELATIONSHIP`. PO status is reconciled with `TREATAS`.
- The as-of logic reads the `'As Of'` slicer, so every measure answers "as of the selected date".
- The HTML/SVG measures (picture, curve, line load, KPI tiles, header) are built in DAX with `CONCATENATEX`. Garment images are stored as chunked base64 text in an `Assets` table.

**Report**: PBIR JSON in `Sewing Floor.Report`, theme in `source/03_Theme_SewingWardrobe.json`.

**Docs**: [data model](docs/data-model.md) · [data-quality checks](docs/data-quality-checks.md) · [glossary](docs/glossary.md)

## Data & privacy

- `data/SEWING_REPORT.xlsx` is a **masked copy** of the source workbook. Every PO number, PR number and PO reference inside remarks has been replaced with a consistent fake number (470…). Brands, styles, quantities and dates are unchanged, so all totals match the original.
- `data/PO_Map.csv` in this repo is an identity map (masked → masked), so the project refreshes as-is. The real map, which links masked numbers back to real ones, is kept private.
- `source/update_po_map.py` adds new POs to a map while keeping existing mappings stable. It needs `openpyxl` (`pip install -r source/requirements.txt`).

## Open it yourself

1. Install **Power BI Desktop** (2025 or later; the project uses PBIP with the TMDL model format).
2. Clone the repo to `C:\SewingDashboard\`. If you use another folder, update the two parameters in *Transform data → Manage parameters*:
   - `pFilePath`: full path to `data\SEWING_REPORT.xlsx`
   - `pAssetFolder`: path to `assets\`
3. Open `Sewing Floor.pbip` and click **Refresh**.
4. The HTML visuals use the **HTML Content** custom visual (Daniel Marsh-Patrick, AppSource). Desktop prompts you to enable it if needed.

## Repository layout

```
Sewing Floor.pbip            ← open this
Sewing Floor.Report/         report pages & visuals (PBIR)
Sewing.SemanticModel/        tables, measures, relationships (TMDL)
assets/                      garment images used by the visuals
data/                        masked workbook, colour map, identity PO map (see data/README.md)
docs/                        data model, data-quality checks, glossary, banner, screenshots
source/                      M, DAX, theme and PO-map script for reading/reuse (see source/README.md)
```

## Assumptions & limits

- **Plan is derived**, not taken from a planning system. Each PO's order quantity is spread evenly over working days (Mon–Sat) from its first sewing day to its ex-factory date. Swap in a real PPC plan by keeping `FactPlan`'s three columns.
- **Ex-factory** comes from the Order sheet; a PO with no ex-factory date is planned on its first sewing day.
- **Late sewing %** is the share of sewn pieces sewn after the PO's ex-factory date.
- Designed for Power BI Desktop. Publishing to the Service needs a work account.

## Changelog

Release notes are in [CHANGELOG.md](CHANGELOG.md).

## Related projects

- [Garment PPC System](https://github.com/tanmaymandal0207-cmyk/garment-ppc-system): PO scheduling with OTIF and line-level machine capacity planning for a garment unit
- [Commercial Intelligence Dashboard](https://github.com/tanmaymandal0207-cmyk/Commercial-Intelligence-Dashboard): Power BI revenue, pricing and lifecycle analysis with 30 DAX measures
- [Inventory Reconciliation](https://github.com/tanmaymandal0207-cmyk/inventory-reconciliation): challan vs stock reconciliation with an audit register

<p align="right"><a href="#top">↑ Back to top</a></p>

## Author

**Tanmay Mandal**, Business Analysis · Operations · ERP · [GitHub](https://github.com/tanmaymandal0207-cmyk) · [LinkedIn](https://www.linkedin.com/in/tanmay-mandal-286623247)

© 2026 Tanmay Mandal. All rights reserved. The repository is public for viewing. No license is granted for reuse.
