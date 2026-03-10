# Construction Expense Dashboard — Build Blueprint

> **For: Claude Code (Senior Developer)**
> **From: Architect / Project Owner**
> **Date: March 2026**

---

## 1. PROJECT OVERVIEW

Build a single-page React web application (`.jsx` artifact) that lets a construction company project manager:

1. **Upload** a messy QuickBooks expense export (CSV or XLSX)
2. **Auto-clean** the data through a processing pipeline
3. **View** an interactive dashboard with charts, summaries, and a flagged-items table

The entire app lives in **one React file**. No backend. No database. All processing happens client-side in the browser.

---

## 2. THE DATA PROBLEM (What You're Solving)

The raw QuickBooks export has these specific quality issues. You MUST handle all of them:

### 2.1 Date Formats (6+ variations in one file)
The date column contains a chaotic mix of formats. Examples from real data:
- `1/17/2026` (M/D/YYYY)
- `2026-01-04` (YYYY-MM-DD)
- `1-1-2026` (M-D-YYYY)
- `2026-01-01 00:00:00` (YYYY-MM-DD with timestamp)
- `01/08/2026` (MM/DD/YYYY)
- `Jan 2, 2026` (Month name D, YYYY)
- `01/07/26` (MM/DD/YY — two-digit year)

**Target output:** All dates normalized to `MM/DD/YYYY` format, sorted chronologically.

### 2.2 Vendor Names (Dozens of variants for ~16 actual vendors)
The same vendor appears under many spellings/capitalizations. Here is the **complete canonical vendor mapping** you must implement:

| Canonical Name | Raw Variants to Match |
|---|---|
| `Sunbelt Rentals` | `Sunbelt Rentals`, `Sun Belt Rentals`, `sunbelt rentals inc`, `SUNBELT`, `Sunbelt Rentals Inc` |
| `Lowe's` | `Lowe's`, `LOWES`, `lowes`, `Lowe's Home Improvement` |
| `John Deere` | `JD Equipment`, `Deere & Co`, `John Deere`, `DEERE`, `JD Equip` |
| `Caterpillar` | `Caterpillar`, `CAT`, `Cat Rental`, `CAT Rental`, `cat` |
| `W.W. Grainger` | `Grainger`, `W.W. Grainger`, `WW Grainger`, `Grainger Inc`, `grainger`, `W.W. Grainger` |
| `HD Supply` | `HD SUPPLY`, `HD Supply`, `HD Supply Inc.`, `hd supply` |
| `Home Depot` | `Home Depot`, `The Home Depot`, `HOME DEPOT`, `home depot` |
| `Ferguson Enterprises` | `Ferguson Enterprises`, `Ferguson`, `FERGUSON` |
| `Office Depot` | `Office Depot`, `OFFICE DEPOT`, `Office Depot Inc`, `OfficeDepot`, `officedepot` |
| `Hilti` | `Hilti`, `HILTI`, `Hilti Inc`, `hilti inc` |
| `ABC Supply` | `ABC Supply`, `ABC SUPPLY CO`, `ABC Supply Co`, `abc supply` |
| `Fastenal` | `Fastenal`, `FASTENAL`, `fastenal` |
| `84 Lumber` | `84 Lumber`, `84 LUMBER`, `84lumber` |
| `United Rentals` | `United Rentals`, `Utd Rentals`, `United Rental`, `UNITED RENTALS` |
| `Shell` | `Shell`, `Shell Gas`, `SHELL`, `shell gas` |

**Implementation approach:** Use fuzzy/normalized matching: lowercase, strip whitespace, strip suffixes like "inc", "co", "inc.", then match against known patterns. For anything that doesn't match, assign `"Unknown"`.

### 2.3 Amount Formats (Mixed types)
The amount column contains:
- Clean floats: `274.74`, `1803.96`
- Dollar-sign strings: `$731.69`, `$3,157.20`
- Strings with commas: `$10,851.92`
- Strings with trailing spaces: `$731.69 `

**Target:** Strip `$`, commas, whitespace → parse to float. Negative values (credits) are valid — preserve them.

### 2.4 Category Normalization
Raw categories are inconsistent. Map them to exactly **6 canonical categories**:

| Canonical Category | Raw Variants |
|---|---|
| `Materials` | `MATERIALS`, `Materials`, `Building Materials`, `Matl`, `Supplies` |
| `Equipment Rental` | `Equipment Rental`, `Equip Rental`, `RENTAL`, `Rentals`, `Rental` |
| `Equipment` | `Equipment`, `Tools & Equipment` |
| `Tools` | `Tools`, `Small Tools` |
| `Office Supplies` | `Office Supplies`, `Office`, `OFFICE`, `Admin` (when clearly office-related) |
| `Fuel` | `Fuel`, `Gas`, `FUEL` |

If a category is `NaN`/missing, attempt to infer from vendor name:
- Shell → `Fuel`
- Office Depot → `Office Supplies`
- Sunbelt Rentals, United Rentals, CAT Rental → `Equipment Rental`
- Caterpillar, John Deere (non-rental) → `Equipment`
- Otherwise → `Materials` (most common default)

### 2.5 Department / Project Normalization
Map the chaotic department field to exactly **7 canonical values**:

| Canonical Department | Raw Variants |
|---|---|
| `Civic Center Project` | `Project - Civic`, `Civic Center`, `Civic Ctr`, `P-2026-001` |
| `River Crossing Project` | `Project - River`, `River Crossing`, `River Project`, `P-2026-003` |
| `Elm Street Project` | `Elm Street`, `Elm St Project`, `Elm St.`, `P-2026-002` |
| `Administration` | `Admin`, `ADMIN`, `Administration`, `Office` |
| `Field Operations` | `Field`, `Field Ops`, `Fld Ops` |
| `Maintenance` | `Maintenance`, `MAINT`, `Maint`, `Equipment Maint`, `Shop` |
| `Unassigned` | `NaN`, blank, anything that doesn't match above |

### 2.6 PO Number Handling
- If value is `"PENDING"` or `"pending"` → keep as `"PENDING"` (this is a flag condition)
- If value is `NaN`/blank → keep as empty (this is a flag condition)
- Otherwise normalize: strip `"PO-"`, `"PO"` prefixes → store the clean number with consistent formatting

### 2.7 Flags to Generate
After cleaning, scan each row and assign flags:

| Flag | Condition |
|---|---|
| `PO Pending` | PO Number = "PENDING" |
| `Missing PO Number` | PO Number is blank/NaN AND amount > $100 |
| `Possible Duplicate (auto-detected)` | Same vendor + same amount + same department + dates within 3 days of each other |
| `Possible Duplicate (noted)` | Notes field contains "DUPLICATE?" (case-insensitive) |

A single row can have multiple flags (combine with semicolons).

---

## 3. APP ARCHITECTURE

### 3.1 Tech Stack
- **React** single-file `.jsx` artifact
- **Tailwind CSS** for styling (utility classes only — no compiler)
- **Recharts** for all charts (`import { BarChart, LineChart, PieChart, ... } from "recharts"`)
- **PapaParse** for CSV parsing (`import * as Papa from 'papaparse'`)
- **SheetJS** for XLSX parsing (`import * as XLSX from 'sheetjs'`)
- **lucide-react** for icons (`import { Upload, AlertTriangle, ... } from "lucide-react"`)

### 3.2 Component Structure (all in one file)
```
App (root)
├── UploadScreen          — shown when no data loaded
│   └── FileDropZone      — drag & drop + click to upload
├── Dashboard             — shown after data processed
│   ├── SummaryCards       — 4-6 KPI cards across the top
│   ├── SpendByProject     — horizontal bar chart
│   ├── SpendByVendor      — horizontal bar chart (top 10)
│   ├── SpendByCategory    — donut/pie chart
│   ├── MonthlyTrend       — line chart
│   ├── FlaggedItemsTable  — sortable/filterable table
│   └── ExportButton       — download cleaned data as CSV
└── DataProcessor          — (utility functions, not a visual component)
```

### 3.3 State Management
Use `useState` at the App level:
```
rawData        — original parsed rows (array of objects)
cleanedData    — processed rows (array of objects)
view           — "upload" | "dashboard"
activeFilters  — { department, vendor, category, flag } for cross-filtering
```

---

## 4. UPLOAD FLOW (Step by Step)

1. User sees a clean upload screen with a large drop zone
2. User drags in a `.csv` or `.xlsx` file (or clicks to browse)
3. **On file select:**
   - If `.csv` → parse with PapaParse
   - If `.xlsx` → parse with SheetJS, take first sheet, convert to array of objects
4. Detect the header row: the first row where column 0 looks like "Date" (case-insensitive)
5. Map columns by header name (flexible — handle slight name variations)
6. Pass raw rows to the **DataProcessor** pipeline
7. Show a brief processing indicator (spinner or progress bar)
8. On complete, switch to dashboard view

**Critical edge case:** The messy file has the header in row 0 (index 0) but it's included as data. The parser must identify and skip it properly.

---

## 5. DATA PROCESSING PIPELINE

Execute these steps IN THIS ORDER on every row:

```
Step 1: Parse & normalize dates → MM/DD/YYYY
Step 2: Clean amounts → strip $, commas, spaces → parseFloat
Step 3: Normalize vendor names → canonical mapping
Step 4: Normalize categories → 6 canonical values (with vendor-based inference for blanks)
Step 5: Normalize departments → 7 canonical values
Step 6: Normalize PO numbers → clean format
Step 7: Generate flags → scan for PO Pending, Missing PO, Duplicates
Step 8: Sort by date ascending
```

**Return:** Array of objects with these exact keys:
```
{
  date: "01/15/2026",
  vendor: "Caterpillar",
  amount: 10793.78,
  category: "Equipment",
  department: "Administration",
  poNumber: "PENDING",
  notes: "DUPLICATE?",
  flags: "PO Pending; Possible Duplicate (noted)"
}
```

---

## 6. DASHBOARD LAYOUT & VISUALIZATIONS

### 6.1 Top Bar
- App title: **"Construction Expense Dashboard"**
- Subtitle showing the date range of the loaded data and total row count
- A **"Upload New File"** button (resets to upload screen)
- An **"Export Clean CSV"** button

### 6.2 Filter Bar (directly below top bar)
A horizontal row of dropdown filters. All charts and the table update reactively when any filter changes:
- **Department** — dropdown with "All" + 7 canonical departments
- **Vendor** — dropdown with "All" + alphabetical vendor list
- **Category** — dropdown with "All" + 6 canonical categories
- **Flags Only** — toggle/checkbox to show only flagged rows

When a filter is active, show a small pill/badge with a clear button next to it.

### 6.3 Summary KPI Cards (row of cards across the top)
Display these 6 KPIs, each in its own card with large number + label:

| KPI | Calculation |
|---|---|
| **Total Spend** | Sum of all amounts (after filters) — format as `$1,143,445` |
| **Transaction Count** | Count of rows (after filters) |
| **Avg Transaction** | Total / Count — format as `$5,318` |
| **Flagged Items** | Count of rows where flags is non-empty |
| **Unique Vendors** | Count of distinct vendor names |
| **Pending POs** | Count of rows where PO = "PENDING" |

### 6.4 Spend by Project / Department — Horizontal Bar Chart
- **Chart type:** Recharts `<BarChart>` with `layout="vertical"`
- **Data:** Group by Department, sum Amount, sort descending
- **Bars:** Single color with value labels on each bar (formatted as `$XXX,XXX`)
- **Height:** Tall enough to show all 7 departments without scrolling

### 6.5 Spend by Vendor (Top 10) — Horizontal Bar Chart
- **Chart type:** Recharts `<BarChart>` with `layout="vertical"`
- **Data:** Group by Vendor, sum Amount, sort descending, take top 10
- **Bars:** Different color from the project chart
- **Labels:** Show dollar amount at end of each bar

### 6.6 Spend by Category — Donut Chart
- **Chart type:** Recharts `<PieChart>` with inner radius (donut style)
- **Data:** Group by Category, sum Amount
- **Center label:** Total spend amount
- **Legend:** Below the chart, showing category name + dollar amount + percentage
- **Colors:** Use a distinct color for each of the 6 categories — pick a professional construction/industrial palette (deep blue, amber, slate, teal, rust, gray)

### 6.7 Monthly Trend — Line Chart
- **Chart type:** Recharts `<LineChart>` or `<AreaChart>`
- **Data:** Group by month (YYYY-MM), sum amounts
- **X-axis:** Month labels
- **Y-axis:** Dollar amounts (formatted)
- **Note:** With the sample data (mostly January 2026 + one February entry), this will be sparse. That's fine — the chart should handle 12+ months gracefully when real data flows in.

### 6.8 Flagged Items Table
This is the **most operationally important** section. Project managers will use this daily.

- **Full-width table** below the charts
- **Columns:** Date | Vendor | Amount | Category | Department | PO # | Flags | Notes
- **Sorting:** Click any column header to sort (ascending/descending toggle)
- **Default sort:** Show flagged items first, then by date descending
- **Row highlighting:**
  - Rows with `Possible Duplicate` flags → light red/pink background
  - Rows with `Missing PO Number` → light yellow background
  - Rows with `PO Pending` → light blue background
  - No flag → white/default
- **Flag pills:** Display each flag as a small colored pill/badge in the Flags column
- **Pagination:** Show 25 rows per page with prev/next controls (the data will be ~200 rows; don't try to render all at once)

### 6.9 Layout Grid
Use a 2-column layout for charts, full width for table:
```
[ KPI Card ][ KPI Card ][ KPI Card ][ KPI Card ][ KPI Card ][ KPI Card ]
[ Spend by Project (left half) ][ Spend by Vendor top 10 (right half)  ]
[ Spend by Category donut (left)][ Monthly Trend line (right half)     ]
[           Flagged Items Table (full width)                            ]
```

---

## 7. DESIGN DIRECTION

**Aesthetic:** Industrial-utilitarian. Think construction site meets modern command center.

- **Background:** Very dark charcoal (`#1a1a2e` or similar dark blue-gray)
- **Cards:** Slightly lighter dark surface (`#16213e` or `#0f3460`) with subtle border
- **Text:** White primary, gray-400 secondary
- **Accent color:** Amber/construction-yellow (`#f59e0b`) for primary actions and highlights
- **Chart palette:** Deep blue, amber, teal, slate, rust, gray — professional, not playful
- **Typography:** Use a clean sans-serif that reads well on dashboards. `font-family: 'system-ui, -apple-system, sans-serif'` is fine here since this is a utility dashboard, not a marketing page
- **Cards:** Rounded corners (`rounded-xl`), subtle shadow
- **Upload zone:** Large dashed border, amber accent on hover, smooth transition

---

## 8. EXPORT FUNCTIONALITY

The **"Export Clean CSV"** button should:
1. Take the current `cleanedData` array (respecting active filters)
2. Convert to CSV with headers: `Date, Vendor, Amount, Category, Department, PO Number, Notes, Flags`
3. Trigger a browser download as `construction_expenses_cleaned_YYYY-MM-DD.csv`

---

## 9. ERROR HANDLING

- **Wrong file type:** If user uploads something other than .csv or .xlsx, show a toast/alert: "Please upload a CSV or XLSX file"
- **No data rows:** If the file parses but has 0 data rows, show: "No expense data found in this file"
- **Missing columns:** If expected columns (Date, Vendor, Amount) can't be detected, show a helpful message listing what was found vs. what was expected
- **Processing errors:** Wrap the pipeline in try/catch, show user-friendly error if parsing fails

---

## 10. SAMPLE DATA FOR TESTING

After building, test with the attached `messy_construction_expenses.xlsx`. The expected clean output should match these known facts:

- **215 rows** after cleaning (1 header row removed from 216)
- **16 unique vendors** (including "Unknown" if any don't map)
- **6 categories:** Equipment Rental, Materials, Equipment, Tools, Office Supplies, Fuel
- **7 departments:** River Crossing Project, Civic Center Project, Elm Street Project, Administration, Field Operations, Maintenance, Unassigned
- **Total spend:** approximately **$1,143,445**
- **Flagged rows:** approximately **108** (46 Missing PO + 36 PO Pending + 26 Duplicates — some rows have multiple flags)
- **1 negative amount** (credit memo: -$1,250 from Ferguson Enterprises)

---

## 11. WHAT NOT TO BUILD

- No backend / no server
- No database
- No authentication
- No multi-page routing
- No separate CSS files — Tailwind utilities only
- No localStorage (not supported in artifact environment)
- Don't over-engineer — this is a tool, not a SaaS product

---

## 12. DEFINITION OF DONE

The build is complete when:
1. ✅ User can upload a messy `.csv` or `.xlsx` file
2. ✅ Data is automatically cleaned using all rules in Section 2
3. ✅ Dashboard renders with all 4 chart types + KPI cards + flagged items table
4. ✅ Filters work across all visualizations
5. ✅ Flagged items are correctly identified and color-coded
6. ✅ Export button downloads a clean CSV
7. ✅ Dark industrial theme is applied consistently
8. ✅ The sample messy file produces ~215 rows, ~$1.14M total, ~108 flagged items
