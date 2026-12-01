# Glossary

[← Back to README](../README.md)

Terms used on the dashboard and in this repository.

| Term | Meaning here |
|---|---|
| **PO** | Purchase order from the buyer. Masked in this repository (see [Data & privacy](../README.md#data--privacy)) |
| **Group** | Part of a PO when one PO covers more than one garment part (e.g. top and bottom) |
| **Ex-factory date** | Date the goods must leave the factory, taken from the Order sheet |
| **Line** | A sewing line on the floor (L01…L28) |
| **Line-day** | One line working on one date; the unit behind line utilisation and changeover |
| **Changeover** | A line-day on which a line sewed more than one PO |
| **Sewn qty** | Pieces reported sewn in the daily sewing report |
| **Plan** | Derived plan: order quantity spread evenly over working days (Mon–Sat) from first sewing day to ex-factory |
| **Completion %** | Cumulative sewn quantity ÷ order quantity, with each PO capped at its own order quantity so over-sewn POs don't hide shortfalls elsewhere |
| **Sewn vs plan (pts)** | Completion % minus planned completion % as of the selected date |
| **Late sewing %** | Share of sewn pieces sewn after the PO's ex-factory date |
| **As-of date** | Date picked on the slider; every visual answers "as of" that date |
| **S-curve** | Cumulative sewn vs cumulative plan over time |
| **Cut / Stitch / GRN** | Lifecycle quantities from the Base sheet: pieces cut, stitched, and received against a goods receipt note |
| **RFD / RFI** | Quantity columns in the Base sheet; together with GRN and in-transit they are subtracted from the scheduled quantity to give **Pending** |
