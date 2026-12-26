# Yuruga Yards | Property Analytics & Decision Support

**Jiayi Chen · The University of Queensland · BISM7202 · 2026**

Individual academic case study | Microsoft Excel · PivotTables · 3D Maps · Solver

## Project overview

Developed a spreadsheet-based decision-support workbook for a rental property management case. The workbook integrates payroll calculations, property and business income records, rental benchmarking, office allocation and Queensland market trends.

| Office locations | Market trend coverage |
|:---:|:---:|
| **5** | **Mar 2012 – Dec 2025** |

## My contribution

- Built Excel formulas for salary lookups, superannuation, commissions, bonuses and take-home balance using the case's prescribed assumptions.
- Integrated office and property information using lookups and database functions.
- Produced PivotTables and PivotCharts to compare annual rent by office and average weekly rent by location, suburb and dwelling type.
- Benchmarked case median rent against the supplied ABS SA2 reference and created an Excel 3D Map.
- Formulated the office redistribution model in Solver and analysed historical rental market trends using the supplied market data.

## 1. Business income and property analysis

Original office-level PivotTable output:

| Office location | Total annual rent (AUD) |
|---|---:|
| Ashgrove | 2,171,283 |
| Corinda | 849,724 |
| Indooroopilly | 7,700,990 |
| Kenmore | 1,634,047 |
| Mount Ommaney | 1,070,850 |
| **Grand total** | **13,426,894** |

These values are copied from the original academic case workbook, not real business revenue.

[Original office totals](evidence/office-annual-rent.csv) · [Property analysis office-level PivotTable extract](evidence/property-analysis-office-totals.csv)

[Original office rent PivotChart XML](source/office-rent-chart.xml) · [Original property analysis PivotChart XML](source/property-analysis-chart.xml)

## 2. Rental benchmarking

![Original Excel 3D Maps screenshot](assets/original-benchmark-map.jpg)

The original model used MEDIAN and FILTER for case rents and nested XLOOKUP formulas to match suburbs to ABS SA2 reference values.

[Selected pre-existing suburb benchmark values](evidence/benchmark-selected-suburbs.csv) — original worksheet values for selected groups, not a new aggregation.

## 3. Office redistribution

The original Office Redistribution sheet formulates the assignment of suburbs to five offices using binary decision cells. SUM and SUMPRODUCT formulas calculate assignment, workloads and the summed-distance objective. The archived Solver report records use of Simplex LP.

The portfolio describes the original model setup only; it does not certify an optimal allocation or claim realised savings.

[Original formula excerpts](docs/FORMULAS.md) (includes payroll, property analysis, benchmarking and Solver formulas).

## 4. Queensland rental market analysis

The original Market Data worksheet compares median weekly rent and total bonds lodged over March 2012 to December 2025.

| Original period | Median weekly rent (AUD) | Total bonds lodged |
|---|---:|---:|
| Mar 2012 | 342 | 486,777 |
| Dec 2025 | 625 | 636,769 |

[Original market data worksheet extract](evidence/market-data.csv) · [Original Excel market trend chart XML](source/market-trends-chart.xml)

The submitted analysis discussed rent trends, benchmark differences and the need to consider dwelling characteristics and update reference data.

## Original evidence

[Evidence and source index](docs/EVIDENCE.md). The full original Excel workbook remains private because it contains employee and property-level records. The public extracts retain the original reported values, formulas and chart definitions. The map is an original embedded screenshot cropped to remove workbook identification and desktop chrome. No new calculations, models or fabricated results have been added.
