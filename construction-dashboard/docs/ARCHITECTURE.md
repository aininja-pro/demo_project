# Construction Expense Dashboard — Architecture

## Overview

Single-page React app that uploads messy QuickBooks expense exports (CSV/XLSX), auto-cleans the data through a normalization pipeline, and renders an interactive dashboard with charts, KPIs, and a flagged-items table.

## Tech Stack

- **Vite** — build tool
- **React** — UI (single file: `src/App.jsx`)
- **Tailwind CSS v4** — styling via `@tailwindcss/vite` plugin
- **Recharts** — BarChart, PieChart, LineChart
- **PapaParse** — CSV parsing
- **SheetJS (xlsx)** — XLSX parsing
- **lucide-react** — icons

## File Structure

```
src/
  App.jsx       — entire application (components + data processing)
  main.jsx      — React root mount
  index.css     — Tailwind import
public/
  messy_construction_expenses.xlsx  — test data (dev only)
```

## Component Tree

```
App (root state: cleanedData, view, error)
├── UploadScreen        — file drop zone, drag-and-drop + click-to-browse
│   └── handles CSV (PapaParse) and XLSX (SheetJS) parsing
├── Dashboard           — shown after data processed
│   ├── FilterBar       — department/vendor/category dropdowns + flagged toggle
│   ├── KPICard x6      — Total Spend, Transactions, Avg, Flagged, Vendors, Pending POs
│   ├── SpendByDepartment — horizontal BarChart (vertical layout)
│   ├── SpendByVendor     — horizontal BarChart, top 10
│   ├── SpendByCategory   — donut PieChart with center total
│   ├── MonthlyTrend      — LineChart
│   └── FlaggedItemsTable — sortable, paginated (25/page), color-coded rows
└── Data Processing (utility functions, not rendered)
```

## Data Processing Pipeline

Executed in order on each row:

1. **Parse dates** — handles 7+ formats including Excel serial numbers, `M/D/YYYY`, `YYYY-MM-DD`, `Jan D, YYYY`, `MM/DD/YY`, timestamps
2. **Clean amounts** — strip `$`, commas, whitespace → `parseFloat`
3. **Normalize vendors** — maps ~65 raw variations → 16 canonical names via lowercase + suffix stripping + lookup table
4. **Normalize categories** — maps raw → 6 canonical values; infers from vendor when blank
5. **Normalize departments** — maps raw → 7 canonical values
6. **Normalize PO numbers** — strip `PO-` prefix, detect `PENDING`
7. **Generate flags** — PO Pending, Missing PO (>$100), Possible Duplicate (auto + noted)
8. **Sort** — ascending by date

## Canonical Values

- **Vendors (16):** Sunbelt Rentals, Lowe's, John Deere, Caterpillar, W.W. Grainger, HD Supply, Home Depot, Ferguson Enterprises, Office Depot, Hilti, ABC Supply, Fastenal, 84 Lumber, United Rentals, Shell, Unknown
- **Categories (6):** Equipment Rental, Materials, Equipment, Tools, Office Supplies, Fuel
- **Departments (7):** Civic Center Project, River Crossing Project, Elm Street Project, Administration, Field Operations, Maintenance, Unassigned

## Cross-Filtering

All charts and the table react to the `FilterBar` dropdowns. Filters are applied via `useMemo` on the `cleanedData` array. Changing any filter updates all visualizations simultaneously.

## Design

Dark industrial theme (`#1a1a2e` background, `#16213e` cards, `#0f3460` header). Amber accent (`#f59e0b`) for primary actions. Chart palette: deep blue, teal, amber, rust, slate, gray.
