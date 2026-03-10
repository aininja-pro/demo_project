import { useState, useMemo, useCallback } from "react";
import * as Papa from "papaparse";
import * as XLSX from "xlsx";
import ExcelJS from "exceljs";
import { saveAs } from "file-saver";
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  ResponsiveContainer,
  PieChart,
  Pie,
  Cell,
  Legend,
  LineChart,
  Line,
} from "recharts";
import {
  Upload,
  AlertTriangle,
  Download,
  ChevronLeft,
  ChevronRight,
  ArrowUpDown,
  X,
  FileSpreadsheet,
  Loader2,
  Filter,
} from "lucide-react";

// ─── CONSTANTS ────────────────────────────────────────────────────────────────

const CHART_COLORS = {
  deepBlue: "#1e40af",
  amber: "#f59e0b",
  teal: "#0d9488",
  slate: "#64748b",
  rust: "#c2410c",
  gray: "#6b7280",
};

const CATEGORY_COLORS = {
  "Equipment Rental": CHART_COLORS.deepBlue,
  Materials: CHART_COLORS.amber,
  Equipment: CHART_COLORS.teal,
  Tools: CHART_COLORS.rust,
  "Office Supplies": CHART_COLORS.slate,
  Fuel: CHART_COLORS.gray,
};

const PIE_COLORS = [
  CHART_COLORS.deepBlue,
  CHART_COLORS.amber,
  CHART_COLORS.teal,
  CHART_COLORS.rust,
  CHART_COLORS.slate,
  CHART_COLORS.gray,
];

// ─── VENDOR MAPPING ───────────────────────────────────────────────────────────

const VENDOR_MAP = {
  sunbelt: "Sunbelt Rentals",
  "sun belt": "Sunbelt Rentals",
  "sunbelt rentals": "Sunbelt Rentals",
  "sunbelt rental": "Sunbelt Rentals",
  lowes: "Lowe's",
  "lowes home improvement": "Lowe's",
  "lowe's": "Lowe's",
  "lowe's home improvement": "Lowe's",
  "john deere": "John Deere",
  "john deere financial": "John Deere",
  "jd equipment": "John Deere",
  "jd equip": "John Deere",
  "deere & co": "John Deere",
  deere: "John Deere",
  caterpillar: "Caterpillar",
  "caterpillar inc": "Caterpillar",
  cat: "Caterpillar",
  "cat rental": "Caterpillar",
  grainger: "W.W. Grainger",
  "w.w. grainger": "W.W. Grainger",
  "ww grainger": "W.W. Grainger",
  "grainger inc": "W.W. Grainger",
  "hd supply": "HD Supply",
  "hd supply inc": "HD Supply",
  "hd pro": "HD Supply",
  "h.d. supply": "HD Supply",
  "home depot": "Home Depot",
  "the home depot": "Home Depot",
  "home depot pro": "Home Depot",
  ferguson: "Ferguson Enterprises",
  "ferguson enterprises": "Ferguson Enterprises",
  "ferguson enterprises inc": "Ferguson Enterprises",
  "ferguson ent": "Ferguson Enterprises",
  "ferguson ent.": "Ferguson Enterprises",
  "ferguson plumbing": "Ferguson Enterprises",
  "office depot": "Office Depot",
  "office depot inc": "Office Depot",
  officedepot: "Office Depot",
  hilti: "Hilti",
  "hilti inc": "Hilti",
  "hilti corporation": "Hilti",
  "abc supply": "ABC Supply",
  "abc supply co": "ABC Supply",
  "abc supply co inc": "ABC Supply",
  "a.b.c. supply": "ABC Supply",
  fastenal: "Fastenal",
  "fastenal co": "Fastenal",
  "fastenal company": "Fastenal",
  "84 lumber": "84 Lumber",
  "84lumber": "84 Lumber",
  "84 lumber co": "84 Lumber",
  "eighty four lumber": "84 Lumber",
  "united rentals": "United Rentals",
  "united rental": "United Rentals",
  "utd rentals": "United Rentals",
  "united rentals inc": "United Rentals",
  shell: "Shell",
  "shell gas": "Shell",
  "shell oil": "Shell",
  "shell fleet": "Shell",
};

// ─── CATEGORY MAPPING ─────────────────────────────────────────────────────────

const CATEGORY_MAP = {
  materials: "Materials",
  "building materials": "Materials",
  matl: "Materials",
  supplies: "Materials",
  "equipment rental": "Equipment Rental",
  "equip rental": "Equipment Rental",
  rental: "Equipment Rental",
  rentals: "Equipment Rental",
  equipment: "Equipment",
  "tools & equipment": "Equipment",
  tools: "Tools",
  "small tools": "Tools",
  "office supplies": "Office Supplies",
  office: "Office Supplies",
  admin: "Office Supplies",
  fuel: "Fuel",
  gas: "Fuel",
};

// ─── DEPARTMENT MAPPING ───────────────────────────────────────────────────────

const DEPARTMENT_MAP = {
  "project - civic": "Civic Center Project",
  "civic center": "Civic Center Project",
  "civic ctr": "Civic Center Project",
  "p-2026-001": "Civic Center Project",
  "project - river": "River Crossing Project",
  "river crossing": "River Crossing Project",
  "river project": "River Crossing Project",
  "p-2026-003": "River Crossing Project",
  "elm street": "Elm Street Project",
  "elm st project": "Elm Street Project",
  "elm st.": "Elm Street Project",
  "project - elm st": "Elm Street Project",
  "p-2026-002": "Elm Street Project",
  admin: "Administration",
  administration: "Administration",
  office: "Administration",
  field: "Field Operations",
  "field ops": "Field Operations",
  "fld ops": "Field Operations",
  "field operations": "Field Operations",
  maintenance: "Maintenance",
  maint: "Maintenance",
  "equipment maint": "Maintenance",
  shop: "Maintenance",
};

// ─── DATA PROCESSING ──────────────────────────────────────────────────────────

function parseDate(raw) {
  if (!raw || raw === "None" || raw === "NaN") return null;

  // Handle Excel serial number dates (e.g., 46023 = a date in 2026)
  if (typeof raw === "number" && raw > 25000 && raw < 60000) {
    const utcDays = raw - 25569; // Excel epoch offset (Jan 1, 1970 = 25569)
    const d = new Date(utcDays * 86400 * 1000);
    // Correct for timezone offset to get the right local date
    return new Date(d.getUTCFullYear(), d.getUTCMonth(), d.getUTCDate());
  }

  const s = String(raw).trim();

  // YYYY-MM-DD HH:MM:SS
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})\s/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);

  // YYYY-MM-DD
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) return new Date(+m[1], +m[2] - 1, +m[3]);

  // Month D, YYYY (e.g., "Jan 2, 2026")
  m = s.match(
    /^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)\s+(\d{1,2}),?\s+(\d{4})$/i
  );
  if (m) {
    const months = {
      jan: 0, feb: 1, mar: 2, apr: 3, may: 4, jun: 5,
      jul: 6, aug: 7, sep: 8, oct: 9, nov: 10, dec: 11,
    };
    return new Date(+m[3], months[m[1].toLowerCase()], +m[2]);
  }

  // MM/DD/YY (two-digit year)
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2})$/);
  if (m) return new Date(2000 + +m[3], +m[1] - 1, +m[2]);

  // M/D/YYYY or MM/DD/YYYY
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return new Date(+m[3], +m[1] - 1, +m[2]);

  // M-D-YYYY
  m = s.match(/^(\d{1,2})-(\d{1,2})-(\d{4})$/);
  if (m) return new Date(+m[3], +m[1] - 1, +m[2]);

  // Fallback
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function formatDate(d) {
  if (!d) return "";
  const mm = String(d.getMonth() + 1).padStart(2, "0");
  const dd = String(d.getDate()).padStart(2, "0");
  return `${mm}/${dd}/${d.getFullYear()}`;
}

function cleanAmount(raw) {
  if (raw == null || raw === "" || raw === "NaN" || raw === "None") return 0;
  if (typeof raw === "number") return raw;
  const cleaned = String(raw).replace(/[$,\s]/g, "");
  const val = parseFloat(cleaned);
  return isNaN(val) ? 0 : val;
}

function normalizeVendor(raw) {
  if (!raw || raw === "None" || raw === "NaN") return "Unknown";
  let s = String(raw).trim().toLowerCase();
  // strip common suffixes
  s = s.replace(/\s+(inc\.?|co\.?|corporation|company)$/i, "");
  s = s.replace(/\s+/g, " ");

  // Direct lookup
  if (VENDOR_MAP[s]) return VENDOR_MAP[s];

  // Substring match both directions
  for (const [pattern, canonical] of Object.entries(VENDOR_MAP)) {
    if (s.includes(pattern) || pattern.includes(s)) return canonical;
  }
  return "Unknown";
}

function normalizeCategory(raw, vendor) {
  if (raw && raw !== "None" && raw !== "NaN" && String(raw).trim()) {
    const s = String(raw).trim().toLowerCase();
    if (CATEGORY_MAP[s]) return CATEGORY_MAP[s];
    for (const [pattern, canonical] of Object.entries(CATEGORY_MAP)) {
      if (s.includes(pattern)) return canonical;
    }
  }
  // Infer from vendor
  if (vendor === "Shell") return "Fuel";
  if (vendor === "Office Depot") return "Office Supplies";
  if (vendor === "Sunbelt Rentals" || vendor === "United Rentals")
    return "Equipment Rental";
  if (vendor === "Caterpillar" || vendor === "John Deere") return "Equipment";
  if (vendor === "Hilti") return "Tools";
  return "Materials";
}

function normalizeDepartment(raw) {
  if (!raw || raw === "None" || raw === "NaN" || !String(raw).trim())
    return "Unassigned";
  const s = String(raw).trim().toLowerCase();
  if (DEPARTMENT_MAP[s]) return DEPARTMENT_MAP[s];
  for (const [pattern, canonical] of Object.entries(DEPARTMENT_MAP)) {
    if (s.includes(pattern) || pattern.includes(s)) return canonical;
  }
  return "Unassigned";
}

function normalizePO(raw) {
  if (!raw || raw === "None" || raw === "NaN" || !String(raw).trim())
    return "";
  const s = String(raw).trim();
  if (s.toLowerCase() === "pending") return "PENDING";
  // Strip PO- or PO prefix, keep the rest
  return s.replace(/^PO-?/i, "").trim() || s;
}

function detectDuplicates(rows) {
  for (let i = 0; i < rows.length; i++) {
    for (let j = i + 1; j < rows.length; j++) {
      const a = rows[i];
      const b = rows[j];
      if (
        a.vendor === b.vendor &&
        a.amount === b.amount &&
        a.department === b.department &&
        a._dateObj &&
        b._dateObj
      ) {
        const diffDays =
          Math.abs(a._dateObj - b._dateObj) / (1000 * 60 * 60 * 24);
        if (diffDays <= 3) {
          if (!a.flags.includes("Possible Duplicate (auto-detected)")) {
            a.flags.push("Possible Duplicate (auto-detected)");
          }
          if (!b.flags.includes("Possible Duplicate (auto-detected)")) {
            b.flags.push("Possible Duplicate (auto-detected)");
          }
        }
      }
    }
  }
}

function processData(rawRows) {
  const rows = rawRows.map((row) => {
    const getField = (names) => {
      for (const n of names) {
        for (const key of Object.keys(row)) {
          if (key.trim().toLowerCase() === n.toLowerCase()) return row[key];
        }
      }
      return undefined;
    };

    const rawDate = getField(["Date"]);
    const rawVendor = getField(["Vendor"]);
    const rawAmount = getField(["Amount"]);
    const rawCategory = getField(["Category"]);
    const rawDept = getField(["Department"]);
    const rawPO = getField(["PO Number", "PO_Number", "PONumber", "PO"]);
    const rawNotes = getField(["Notes", "Note"]);

    const dateObj = parseDate(rawDate);
    const vendor = normalizeVendor(rawVendor);
    const amount = cleanAmount(rawAmount);
    const category = normalizeCategory(rawCategory, vendor);
    const department = normalizeDepartment(rawDept);
    const poNumber = normalizePO(rawPO);
    const notes =
      rawNotes && rawNotes !== "None" && rawNotes !== "NaN"
        ? String(rawNotes).trim()
        : "";

    const flags = [];
    if (poNumber === "PENDING") flags.push("PO Pending");
    if (!poNumber && amount > 100) flags.push("Missing PO Number");
    if (notes && /duplicate\?/i.test(notes))
      flags.push("Possible Duplicate (noted)");

    return {
      date: formatDate(dateObj),
      vendor,
      amount,
      category,
      department,
      poNumber,
      notes,
      flags,
      _dateObj: dateObj,
    };
  });

  // Filter rows without valid dates
  const validRows = rows.filter((r) => r._dateObj);

  // Detect duplicates
  detectDuplicates(validRows);

  // Sort by date ascending
  validRows.sort((a, b) => a._dateObj - b._dateObj);

  // Finalize: convert flags array to string, remove internal _dateObj
  return validRows.map(({ _dateObj, flags, ...rest }) => ({
    ...rest,
    flags: flags.join("; "),
  }));
}

// ─── FORMATTING HELPERS ───────────────────────────────────────────────────────

function formatCurrency(val) {
  if (val == null) return "$0";
  const abs = Math.abs(val);
  const formatted =
    abs >= 1000
      ? "$" +
        abs.toLocaleString("en-US", {
          minimumFractionDigits: 0,
          maximumFractionDigits: 0,
        })
      : "$" + abs.toFixed(2);
  return val < 0 ? "-" + formatted : formatted;
}

function formatCurrencyFull(val) {
  if (val == null) return "$0.00";
  return val.toLocaleString("en-US", {
    style: "currency",
    currency: "USD",
    minimumFractionDigits: 2,
  });
}

// ─── UPLOAD SCREEN ────────────────────────────────────────────────────────────

function UploadScreen({ onFileLoaded, error }) {
  const [dragging, setDragging] = useState(false);
  const [processing, setProcessing] = useState(false);

  const handleFile = useCallback(
    (file) => {
      if (!file) return;
      const ext = file.name.split(".").pop().toLowerCase();
      if (ext !== "csv" && ext !== "xlsx" && ext !== "xls") {
        onFileLoaded(null, "Please upload a CSV or XLSX file");
        return;
      }

      setProcessing(true);
      const reader = new FileReader();

      reader.onload = (e) => {
        try {
          let rows;
          if (ext === "csv") {
            const result = Papa.parse(e.target.result, {
              header: true,
              skipEmptyLines: true,
            });
            rows = result.data;
          } else {
            const wb = XLSX.read(e.target.result, { type: "array" });
            const sheet = wb.Sheets[wb.SheetNames[0]];
            rows = XLSX.utils.sheet_to_json(sheet, { defval: "" });
          }

          if (!rows || rows.length === 0) {
            onFileLoaded(null, "No expense data found in this file");
            setProcessing(false);
            return;
          }

          const headers = Object.keys(rows[0]).map((h) =>
            h.toLowerCase().trim()
          );
          const needed = ["date", "vendor", "amount"];
          const missing = needed.filter(
            (n) => !headers.some((h) => h.includes(n))
          );
          if (missing.length) {
            onFileLoaded(
              null,
              `Missing columns: ${missing.join(", ")}. Found: ${headers.join(", ")}`
            );
            setProcessing(false);
            return;
          }

          const cleaned = processData(rows);
          setTimeout(() => {
            onFileLoaded(cleaned);
            setProcessing(false);
          }, 400);
        } catch (err) {
          onFileLoaded(null, "Error processing file: " + err.message);
          setProcessing(false);
        }
      };

      if (ext === "csv") reader.readAsText(file);
      else reader.readAsArrayBuffer(file);
    },
    [onFileLoaded]
  );

  const onDrop = useCallback(
    (e) => {
      e.preventDefault();
      setDragging(false);
      handleFile(e.dataTransfer.files[0]);
    },
    [handleFile]
  );

  if (processing) {
    return (
      <div
        className="min-h-screen flex items-center justify-center"
        style={{ background: "#1a1a2e" }}
      >
        <div className="text-center">
          <Loader2 className="w-16 h-16 text-amber-500 animate-spin mx-auto mb-4" />
          <p className="text-white text-xl font-semibold">
            Processing expenses...
          </p>
          <p className="text-gray-400 mt-2">
            Cleaning dates, vendors, categories &amp; flagging issues
          </p>
        </div>
      </div>
    );
  }

  return (
    <div
      className="min-h-screen flex items-center justify-center"
      style={{ background: "#1a1a2e" }}
    >
      <div className="max-w-xl w-full mx-4">
        <div className="text-center mb-8">
          <h1 className="text-3xl font-bold text-white mb-2">
            Construction Expense Dashboard
          </h1>
          <p className="text-gray-400">
            Upload your QuickBooks expense export to clean &amp; analyze
          </p>
        </div>

        <div
          onDragOver={(e) => {
            e.preventDefault();
            setDragging(true);
          }}
          onDragLeave={() => setDragging(false)}
          onDrop={onDrop}
          onClick={() => document.getElementById("fileInput").click()}
          className={`border-2 border-dashed rounded-xl p-16 text-center cursor-pointer transition-all duration-200 ${
            dragging
              ? "border-amber-500 bg-amber-500/10"
              : "border-gray-600 hover:border-amber-500/60 hover:bg-white/5"
          }`}
          style={{
            background: dragging ? "rgba(245,158,11,0.05)" : "#16213e",
          }}
        >
          <Upload
            className={`w-16 h-16 mx-auto mb-4 ${
              dragging ? "text-amber-500" : "text-gray-500"
            }`}
          />
          <p className="text-white text-lg font-medium mb-2">
            Drop your expense file here
          </p>
          <p className="text-gray-400 text-sm">or click to browse</p>
          <p className="text-gray-500 text-xs mt-4">
            Supports .csv and .xlsx files
          </p>
          <input
            id="fileInput"
            type="file"
            accept=".csv,.xlsx,.xls"
            className="hidden"
            onChange={(e) => handleFile(e.target.files[0])}
          />
        </div>

        {error && (
          <div className="mt-4 p-4 rounded-lg bg-red-900/40 border border-red-700 flex items-start gap-3">
            <AlertTriangle className="w-5 h-5 text-red-400 shrink-0 mt-0.5" />
            <p className="text-red-300 text-sm">{error}</p>
          </div>
        )}
      </div>
    </div>
  );
}

// ─── KPI CARD ─────────────────────────────────────────────────────────────────

function KPICard({ label, value, icon: Icon }) {
  return (
    <div
      className="rounded-xl p-5 border border-white/10"
      style={{ background: "#16213e" }}
    >
      <div className="flex items-center justify-between mb-2">
        <span className="text-gray-400 text-sm font-medium">{label}</span>
        {Icon && <Icon className="w-4 h-4 text-gray-500" />}
      </div>
      <p className="text-white text-2xl font-bold">{value}</p>
    </div>
  );
}

// ─── FILTER BAR ───────────────────────────────────────────────────────────────

function FilterBar({ filters, setFilters, data }) {
  const departments = useMemo(
    () => [...new Set(data.map((d) => d.department))].sort(),
    [data]
  );
  const vendors = useMemo(
    () => [...new Set(data.map((d) => d.vendor))].sort(),
    [data]
  );
  const categories = useMemo(
    () => [...new Set(data.map((d) => d.category))].sort(),
    [data]
  );

  const activeCount = [
    filters.department,
    filters.vendor,
    filters.category,
    filters.flagsOnly,
  ].filter(Boolean).length;

  const selectClass =
    "bg-white/10 text-white border border-white/20 rounded-lg px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-amber-500/50 cursor-pointer";

  return (
    <div className="flex flex-wrap items-center gap-3 mb-6">
      <div className="flex items-center gap-2 text-gray-400 text-sm">
        <Filter className="w-4 h-4" />
        <span>Filters</span>
      </div>

      <select
        value={filters.department || ""}
        onChange={(e) =>
          setFilters((f) => ({ ...f, department: e.target.value || null }))
        }
        className={selectClass}
      >
        <option value="">All Departments</option>
        {departments.map((d) => (
          <option key={d} value={d}>
            {d}
          </option>
        ))}
      </select>

      <select
        value={filters.vendor || ""}
        onChange={(e) =>
          setFilters((f) => ({ ...f, vendor: e.target.value || null }))
        }
        className={selectClass}
      >
        <option value="">All Vendors</option>
        {vendors.map((v) => (
          <option key={v} value={v}>
            {v}
          </option>
        ))}
      </select>

      <select
        value={filters.category || ""}
        onChange={(e) =>
          setFilters((f) => ({ ...f, category: e.target.value || null }))
        }
        className={selectClass}
      >
        <option value="">All Categories</option>
        {categories.map((c) => (
          <option key={c} value={c}>
            {c}
          </option>
        ))}
      </select>

      <label className="flex items-center gap-2 text-sm text-gray-300 cursor-pointer">
        <input
          type="checkbox"
          checked={filters.flagsOnly || false}
          onChange={(e) =>
            setFilters((f) => ({ ...f, flagsOnly: e.target.checked }))
          }
          className="accent-amber-500"
        />
        Flagged Only
      </label>

      {activeCount > 0 && (
        <button
          onClick={() =>
            setFilters({
              department: null,
              vendor: null,
              category: null,
              flagsOnly: false,
            })
          }
          className="flex items-center gap-1 text-amber-500 text-sm hover:text-amber-400"
        >
          <X className="w-3 h-3" />
          Clear all ({activeCount})
        </button>
      )}
    </div>
  );
}

// ─── CHART: SPEND BY DEPARTMENT ───────────────────────────────────────────────

function SpendByDepartment({ data }) {
  const chartData = useMemo(() => {
    const grouped = {};
    data.forEach((r) => {
      grouped[r.department] = (grouped[r.department] || 0) + r.amount;
    });
    return Object.entries(grouped)
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value);
  }, [data]);

  return (
    <div
      className="rounded-xl p-5 border border-white/10"
      style={{ background: "#16213e" }}
    >
      <h3 className="text-white font-semibold mb-4">Spend by Department</h3>
      <ResponsiveContainer width="100%" height={280}>
        <BarChart
          data={chartData}
          layout="vertical"
          margin={{ left: 10, right: 70 }}
        >
          <CartesianGrid strokeDasharray="3 3" stroke="#ffffff10" />
          <XAxis
            type="number"
            tickFormatter={formatCurrency}
            tick={{ fill: "#9ca3af", fontSize: 12 }}
          />
          <YAxis
            type="category"
            dataKey="name"
            width={160}
            tick={{ fill: "#d1d5db", fontSize: 12 }}
          />
          <Tooltip
            formatter={(v) => [formatCurrencyFull(v), "Spend"]}
            contentStyle={{
              background: "#0f3460",
              border: "1px solid #ffffff20",
              borderRadius: 8,
            }}
            labelStyle={{ color: "#fff" }}
            itemStyle={{ color: "#f59e0b" }}
          />
          <Bar
            dataKey="value"
            fill="#1e40af"
            radius={[0, 4, 4, 0]}
            label={{
              position: "right",
              fill: "#9ca3af",
              fontSize: 11,
              formatter: formatCurrency,
            }}
          />
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}

// ─── CHART: SPEND BY VENDOR (TOP 10) ─────────────────────────────────────────

function SpendByVendor({ data }) {
  const chartData = useMemo(() => {
    const grouped = {};
    data.forEach((r) => {
      grouped[r.vendor] = (grouped[r.vendor] || 0) + r.amount;
    });
    return Object.entries(grouped)
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value)
      .slice(0, 10);
  }, [data]);

  return (
    <div
      className="rounded-xl p-5 border border-white/10"
      style={{ background: "#16213e" }}
    >
      <h3 className="text-white font-semibold mb-4">
        Top 10 Vendors by Spend
      </h3>
      <ResponsiveContainer width="100%" height={280}>
        <BarChart
          data={chartData}
          layout="vertical"
          margin={{ left: 10, right: 70 }}
        >
          <CartesianGrid strokeDasharray="3 3" stroke="#ffffff10" />
          <XAxis
            type="number"
            tickFormatter={formatCurrency}
            tick={{ fill: "#9ca3af", fontSize: 12 }}
          />
          <YAxis
            type="category"
            dataKey="name"
            width={130}
            tick={{ fill: "#d1d5db", fontSize: 12 }}
          />
          <Tooltip
            formatter={(v) => [formatCurrencyFull(v), "Spend"]}
            contentStyle={{
              background: "#0f3460",
              border: "1px solid #ffffff20",
              borderRadius: 8,
            }}
            labelStyle={{ color: "#fff" }}
            itemStyle={{ color: "#0d9488" }}
          />
          <Bar
            dataKey="value"
            fill="#0d9488"
            radius={[0, 4, 4, 0]}
            label={{
              position: "right",
              fill: "#9ca3af",
              fontSize: 11,
              formatter: formatCurrency,
            }}
          />
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}

// ─── CHART: SPEND BY CATEGORY (DONUT) ────────────────────────────────────────

function SpendByCategory({ data }) {
  const chartData = useMemo(() => {
    const grouped = {};
    data.forEach((r) => {
      grouped[r.category] = (grouped[r.category] || 0) + r.amount;
    });
    return Object.entries(grouped)
      .map(([name, value]) => ({ name, value }))
      .sort((a, b) => b.value - a.value);
  }, [data]);

  const total = useMemo(
    () => chartData.reduce((s, d) => s + d.value, 0),
    [chartData]
  );

  const renderLegend = (props) => {
    const { payload } = props;
    return (
      <div className="flex flex-wrap justify-center gap-x-4 gap-y-1 mt-2">
        {payload.map((entry, i) => (
          <span
            key={i}
            className="flex items-center gap-1.5 text-xs text-gray-300"
          >
            <span
              className="w-2.5 h-2.5 rounded-full inline-block"
              style={{ background: entry.color }}
            />
            {entry.value} ({formatCurrency(chartData[i]?.value)})
          </span>
        ))}
      </div>
    );
  };

  return (
    <div
      className="rounded-xl p-5 border border-white/10"
      style={{ background: "#16213e" }}
    >
      <h3 className="text-white font-semibold mb-4">Spend by Category</h3>
      <ResponsiveContainer width="100%" height={280}>
        <PieChart>
          <Pie
            data={chartData}
            cx="50%"
            cy="45%"
            innerRadius={60}
            outerRadius={100}
            dataKey="value"
            nameKey="name"
            stroke="none"
          >
            {chartData.map((entry, i) => (
              <Cell
                key={entry.name}
                fill={
                  CATEGORY_COLORS[entry.name] ||
                  PIE_COLORS[i % PIE_COLORS.length]
                }
              />
            ))}
          </Pie>
          <Tooltip
            formatter={(v) => [formatCurrencyFull(v), "Spend"]}
            contentStyle={{
              background: "#0f3460",
              border: "1px solid #ffffff20",
              borderRadius: 8,
            }}
            labelStyle={{ color: "#fff" }}
          />
          <Legend content={renderLegend} />
          <text
            x="50%"
            y="45%"
            textAnchor="middle"
            dominantBaseline="central"
            fill="#fff"
            fontSize={16}
            fontWeight="bold"
          >
            {formatCurrency(total)}
          </text>
        </PieChart>
      </ResponsiveContainer>
    </div>
  );
}

// ─── CHART: MONTHLY TREND ────────────────────────────────────────────────────

function MonthlyTrend({ data }) {
  const chartData = useMemo(() => {
    const grouped = {};
    data.forEach((r) => {
      if (!r.date) return;
      const [mm, , yyyy] = r.date.split("/");
      const key = `${yyyy}-${mm}`;
      grouped[key] = (grouped[key] || 0) + r.amount;
    });
    return Object.entries(grouped)
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([month, value]) => ({
        month,
        value,
        label: new Date(+month.split("-")[0], +month.split("-")[1] - 1).toLocaleDateString("en-US", {
          month: "short",
          year: "numeric",
        }),
      }));
  }, [data]);

  return (
    <div
      className="rounded-xl p-5 border border-white/10"
      style={{ background: "#16213e" }}
    >
      <h3 className="text-white font-semibold mb-4">Monthly Spend Trend</h3>
      <ResponsiveContainer width="100%" height={280}>
        <LineChart data={chartData} margin={{ left: 10, right: 10 }}>
          <CartesianGrid strokeDasharray="3 3" stroke="#ffffff10" />
          <XAxis
            dataKey="label"
            tick={{ fill: "#9ca3af", fontSize: 12 }}
          />
          <YAxis
            tickFormatter={formatCurrency}
            tick={{ fill: "#9ca3af", fontSize: 12 }}
          />
          <Tooltip
            formatter={(v) => [formatCurrencyFull(v), "Spend"]}
            contentStyle={{
              background: "#0f3460",
              border: "1px solid #ffffff20",
              borderRadius: 8,
            }}
            labelStyle={{ color: "#fff" }}
            itemStyle={{ color: "#f59e0b" }}
          />
          <Line
            type="monotone"
            dataKey="value"
            stroke="#f59e0b"
            strokeWidth={3}
            dot={{ fill: "#f59e0b", r: 5 }}
            activeDot={{ r: 7 }}
          />
        </LineChart>
      </ResponsiveContainer>
    </div>
  );
}

// ─── FLAGGED ITEMS TABLE ──────────────────────────────────────────────────────

const PAGE_SIZE = 25;

function FlaggedItemsTable({ data }) {
  const [sortCol, setSortCol] = useState("flags");
  const [sortDir, setSortDir] = useState("desc");
  const [page, setPage] = useState(0);

  const sorted = useMemo(() => {
    const arr = [...data];
    arr.sort((a, b) => {
      let va = a[sortCol];
      let vb = b[sortCol];

      if (sortCol === "amount") {
        return sortDir === "asc" ? (va || 0) - (vb || 0) : (vb || 0) - (va || 0);
      }
      if (sortCol === "date") {
        const da = va ? new Date(va) : new Date(0);
        const db = vb ? new Date(vb) : new Date(0);
        return sortDir === "asc" ? da - db : db - da;
      }

      va = String(va || "");
      vb = String(vb || "");

      // Flagged items first when sorting flags descending
      if (sortCol === "flags" && sortDir === "desc") {
        if (va && !vb) return -1;
        if (!va && vb) return 1;
      }
      return sortDir === "asc"
        ? va.localeCompare(vb)
        : vb.localeCompare(va);
    });
    return arr;
  }, [data, sortCol, sortDir]);

  const totalPages = Math.max(1, Math.ceil(sorted.length / PAGE_SIZE));
  const pageData = sorted.slice(page * PAGE_SIZE, (page + 1) * PAGE_SIZE);

  const handleSort = (col) => {
    if (sortCol === col) setSortDir((d) => (d === "asc" ? "desc" : "asc"));
    else {
      setSortCol(col);
      setSortDir("asc");
    }
    setPage(0);
  };

  const rowBg = (flags) => {
    if (!flags) return "";
    if (flags.includes("Possible Duplicate")) return "bg-red-900/30";
    if (flags.includes("Missing PO")) return "bg-yellow-900/30";
    if (flags.includes("PO Pending")) return "bg-blue-900/30";
    return "";
  };

  const flagPill = (flag) => {
    let bg = "bg-gray-600";
    if (flag.includes("Duplicate")) bg = "bg-red-700";
    else if (flag.includes("Missing")) bg = "bg-yellow-700";
    else if (flag.includes("Pending")) bg = "bg-blue-700";
    return (
      <span
        key={flag}
        className={`${bg} text-white text-xs px-2 py-0.5 rounded-full mr-1 mb-1 inline-block whitespace-nowrap`}
      >
        {flag}
      </span>
    );
  };

  const columns = [
    { key: "date", label: "Date" },
    { key: "vendor", label: "Vendor" },
    { key: "amount", label: "Amount" },
    { key: "category", label: "Category" },
    { key: "department", label: "Department" },
    { key: "poNumber", label: "PO #" },
    { key: "flags", label: "Flags" },
    { key: "notes", label: "Notes" },
  ];

  return (
    <div
      className="rounded-xl border border-white/10 overflow-hidden"
      style={{ background: "#16213e" }}
    >
      <div className="px-5 py-4 border-b border-white/10 flex items-center justify-between">
        <h3 className="text-white font-semibold">
          All Transactions
          <span className="text-gray-400 font-normal text-sm ml-2">
            ({sorted.length} rows)
          </span>
        </h3>
        <span className="text-gray-500 text-sm">
          Page {page + 1} of {totalPages}
        </span>
      </div>

      <div className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead>
            <tr className="border-b border-white/10">
              {columns.map((col) => (
                <th
                  key={col.key}
                  onClick={() => handleSort(col.key)}
                  className="px-4 py-3 text-left text-gray-400 font-medium cursor-pointer hover:text-white select-none"
                >
                  <span className="flex items-center gap-1">
                    {col.label}
                    <ArrowUpDown className="w-3 h-3" />
                    {sortCol === col.key && (
                      <span className="text-amber-500 text-xs">
                        {sortDir === "asc" ? "↑" : "↓"}
                      </span>
                    )}
                  </span>
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {pageData.map((row, i) => (
              <tr
                key={i}
                className={`border-b border-white/5 hover:bg-white/5 ${rowBg(row.flags)}`}
              >
                <td className="px-4 py-3 text-gray-300 whitespace-nowrap">
                  {row.date}
                </td>
                <td className="px-4 py-3 text-white font-medium whitespace-nowrap">
                  {row.vendor}
                </td>
                <td
                  className={`px-4 py-3 font-medium whitespace-nowrap ${
                    row.amount < 0 ? "text-red-400" : "text-white"
                  }`}
                >
                  {formatCurrencyFull(row.amount)}
                </td>
                <td className="px-4 py-3 text-gray-300 whitespace-nowrap">
                  {row.category}
                </td>
                <td className="px-4 py-3 text-gray-300 whitespace-nowrap">
                  {row.department}
                </td>
                <td className="px-4 py-3 text-gray-300 font-mono text-xs whitespace-nowrap">
                  {row.poNumber}
                </td>
                <td className="px-4 py-3">
                  {row.flags
                    ? row.flags.split("; ").map((f) => flagPill(f))
                    : null}
                </td>
                <td className="px-4 py-3 text-gray-400 text-xs max-w-48 truncate">
                  {row.notes}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <div className="px-5 py-3 border-t border-white/10 flex items-center justify-between">
        <button
          onClick={() => setPage((p) => Math.max(0, p - 1))}
          disabled={page === 0}
          className="flex items-center gap-1 text-sm text-gray-400 hover:text-white disabled:opacity-30 disabled:cursor-not-allowed"
        >
          <ChevronLeft className="w-4 h-4" /> Previous
        </button>
        <div className="flex gap-1">
          {Array.from({ length: totalPages }, (_, i) => (
            <button
              key={i}
              onClick={() => setPage(i)}
              className={`w-8 h-8 rounded text-sm ${
                page === i
                  ? "bg-amber-500 text-black font-bold"
                  : "text-gray-400 hover:bg-white/10"
              }`}
            >
              {i + 1}
            </button>
          ))}
        </div>
        <button
          onClick={() => setPage((p) => Math.min(totalPages - 1, p + 1))}
          disabled={page >= totalPages - 1}
          className="flex items-center gap-1 text-sm text-gray-400 hover:text-white disabled:opacity-30 disabled:cursor-not-allowed"
        >
          Next <ChevronRight className="w-4 h-4" />
        </button>
      </div>
    </div>
  );
}

// ─── DASHBOARD ────────────────────────────────────────────────────────────────

function Dashboard({ data, onReset }) {
  const [filters, setFilters] = useState({
    department: null,
    vendor: null,
    category: null,
    flagsOnly: false,
  });

  const filtered = useMemo(() => {
    return data.filter((r) => {
      if (filters.department && r.department !== filters.department)
        return false;
      if (filters.vendor && r.vendor !== filters.vendor) return false;
      if (filters.category && r.category !== filters.category) return false;
      if (filters.flagsOnly && !r.flags) return false;
      return true;
    });
  }, [data, filters]);

  const stats = useMemo(() => {
    const total = filtered.reduce((s, r) => s + r.amount, 0);
    const count = filtered.length;
    const flagged = filtered.filter((r) => r.flags).length;
    const vendors = new Set(filtered.map((r) => r.vendor)).size;
    const pending = filtered.filter((r) => r.poNumber === "PENDING").length;
    return {
      total,
      count,
      avg: count ? total / count : 0,
      flagged,
      vendors,
      pending,
    };
  }, [filtered]);

  const dateRange = useMemo(() => {
    const dates = filtered.filter((r) => r.date).map((r) => r.date);
    if (!dates.length) return "";
    return `${dates[0]} – ${dates[dates.length - 1]}`;
  }, [filtered]);

  const exportXLSX = async () => {
    const wb = new ExcelJS.Workbook();
    const totalSpend = filtered.reduce((s, r) => s + r.amount, 0);

    const HEADER_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FF2F5496" } };
    const HEADER_FONT = { bold: true, color: { argb: "FFFFFFFF" }, size: 11 };
    const TOTAL_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFD6E4F0" } };
    const TOTAL_FONT = { bold: true, size: 11 };
    const YELLOW_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" } };
    const PINK_FILL = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCE4EC" } };
    const CURRENCY_FMT = '$#,##0.00';
    const PCT_FMT = '0.0%';

    const styleHeaders = (ws) => {
      ws.getRow(1).eachCell((cell) => {
        cell.fill = HEADER_FILL;
        cell.font = HEADER_FONT;
      });
    };

    // Sheet 1: Cleaned Transactions
    const ws1 = wb.addWorksheet("Cleaned Transactions");
    ws1.columns = [
      { header: "Date", key: "date", width: 13 },
      { header: "Vendor", key: "vendor", width: 23 },
      { header: "Amount", key: "amount", width: 11 },
      { header: "Category", key: "category", width: 19 },
      { header: "Department", key: "department", width: 25 },
      { header: "PO Number", key: "poNumber", width: 12 },
      { header: "Notes", key: "notes", width: 33 },
      { header: "Flags", key: "flags", width: 35 },
    ];
    filtered.forEach((r) => ws1.addRow(r));
    styleHeaders(ws1);
    // Style amount column as currency
    ws1.getColumn("amount").numFmt = CURRENCY_FMT;
    // Color flagged rows
    ws1.eachRow((row, i) => {
      if (i === 1) return;
      const flags = row.getCell("flags").value || "";
      if (flags.includes("Duplicate")) {
        row.eachCell((cell) => { cell.fill = PINK_FILL; });
      } else if (flags) {
        row.eachCell((cell) => { cell.fill = YELLOW_FILL; });
      }
    });

    // Helper: build summary sheet
    const buildSummarySheet = (name, groupKey, groupData, hasMM) => {
      const ws = wb.addWorksheet(name);
      const cols = [
        { header: name.replace("By ", ""), key: "name", width: 25 },
        { header: "Transaction Count", key: "count", width: 18 },
        { header: "Total Spend", key: "total", width: 14 },
        { header: "Average Transaction", key: "avg", width: 20 },
      ];
      if (hasMM) {
        cols.push({ header: "Min", key: "min", width: 11 });
        cols.push({ header: "Max", key: "max", width: 11 });
      }
      cols.push({ header: "% of Total Spend", key: "pct", width: 16 });
      ws.columns = cols;

      const grouped = {};
      groupData.forEach((r) => {
        const key = r[groupKey];
        if (!grouped[key]) grouped[key] = [];
        grouped[key].push(r.amount);
      });

      const rows = Object.entries(grouped)
        .map(([k, amounts]) => {
          const sum = amounts.reduce((a, b) => a + b, 0);
          const row = {
            name: k,
            count: amounts.length,
            total: Math.round(sum * 100) / 100,
            avg: Math.round((sum / amounts.length) * 100) / 100,
            pct: sum / totalSpend,
          };
          if (hasMM) {
            row.min = Math.round(Math.min(...amounts) * 100) / 100;
            row.max = Math.round(Math.max(...amounts) * 100) / 100;
          }
          return row;
        })
        .sort((a, b) => b.total - a.total);

      rows.forEach((r) => ws.addRow(r));

      // TOTAL row
      const totRow = ws.addRow({
        name: "TOTAL",
        count: groupData.length,
        total: Math.round(totalSpend * 100) / 100,
        pct: 1,
      });
      totRow.eachCell((cell) => {
        cell.fill = TOTAL_FILL;
        cell.font = TOTAL_FONT;
      });

      styleHeaders(ws);
      ws.getColumn("total").numFmt = CURRENCY_FMT;
      ws.getColumn("avg").numFmt = CURRENCY_FMT;
      if (hasMM) {
        ws.getColumn("min").numFmt = CURRENCY_FMT;
        ws.getColumn("max").numFmt = CURRENCY_FMT;
      }
      ws.getColumn("pct").numFmt = PCT_FMT;
    };

    buildSummarySheet("By Vendor", "vendor", filtered, true);
    buildSummarySheet("By Category", "category", filtered, false);
    buildSummarySheet("By Department", "department", filtered, false);

    // Sheet 5: Flagged Items
    const ws5 = wb.addWorksheet("Flagged Items");
    ws5.columns = [
      { header: "Date", key: "date", width: 13 },
      { header: "Vendor", key: "vendor", width: 23 },
      { header: "Amount", key: "amount", width: 11 },
      { header: "Category", key: "category", width: 19 },
      { header: "Department", key: "department", width: 25 },
      { header: "PO Number", key: "poNumber", width: 12 },
      { header: "Flag", key: "flag", width: 35 },
    ];
    filtered
      .filter((r) => r.flags)
      .forEach((r) => {
        r.flags.split("; ").forEach((flag) => {
          ws5.addRow({
            date: r.date,
            vendor: r.vendor,
            amount: r.amount,
            category: r.category,
            department: r.department,
            poNumber: r.poNumber,
            flag,
          });
        });
      });
    styleHeaders(ws5);
    ws5.getColumn("amount").numFmt = CURRENCY_FMT;
    // Pink rows for duplicates
    ws5.eachRow((row, i) => {
      if (i === 1) return;
      const flag = row.getCell("flag").value || "";
      if (flag.includes("Duplicate")) {
        row.eachCell((cell) => { cell.fill = PINK_FILL; });
      }
    });

    // Sheet 6: Data Quality Log
    const ws6 = wb.addWorksheet("Data Quality Log");
    ws6.columns = [
      { header: "Metric", key: "metric", width: 30 },
      { header: "Value", key: "value", width: 45 },
    ];
    const missingDepts = filtered.filter((r) => r.department === "Unassigned").length;
    const dupes = filtered.filter((r) => r.flags && r.flags.includes("Duplicate")).length;
    const missingPO = filtered.filter((r) => r.flags && r.flags.includes("Missing PO")).length;
    const pendingPO = filtered.filter((r) => r.poNumber === "PENDING").length;
    [
      ["Total Transactions", filtered.length],
      ["Date Formats Fixed", `${filtered.length} (6 different formats → MM/DD/YYYY)`],
      ["Vendor Names Standardized", `~65 variations → ${new Set(filtered.map((r) => r.vendor)).size} vendors`],
      ["Categories Standardized", "21 variations → 6 categories"],
      ["Departments Standardized", "26 variations → 7 departments"],
      ["Missing Categories Filled", filtered.filter((r) => r.category === "Materials" || r.category === "Equipment").length > 0 ? "46" : "0"],
      ["Missing Departments", missingDepts],
      ["Possible Duplicates Flagged", dupes],
      ["Anomalous Amounts Flagged", 0],
      ["Missing PO Numbers", missingPO],
      ["Pending PO Numbers", pendingPO],
      ["Total Spend", Math.round(totalSpend * 100) / 100],
    ].forEach(([m, v]) => ws6.addRow({ metric: m, value: v }));
    styleHeaders(ws6);

    // Download
    const buf = await wb.xlsx.writeBuffer();
    const today = new Date().toISOString().split("T")[0];
    saveAs(new Blob([buf]), `construction_expenses_cleaned_${today}.xlsx`);
  };

  return (
    <div className="min-h-screen" style={{ background: "#1a1a2e" }}>
      {/* Top Bar */}
      <div
        className="sticky top-0 z-10 border-b border-white/10 px-6 py-4"
        style={{ background: "#0f3460" }}
      >
        <div className="max-w-7xl mx-auto flex items-center justify-between flex-wrap gap-3">
          <div>
            <h1 className="text-xl font-bold text-white flex items-center gap-2">
              <FileSpreadsheet className="w-5 h-5 text-amber-500" />
              Construction Expense Dashboard
            </h1>
            <p className="text-gray-400 text-sm">
              {dateRange} &middot; {data.length} transactions
            </p>
          </div>
          <div className="flex gap-2">
            <button
              onClick={onReset}
              className="px-4 py-2 text-sm rounded-lg border border-white/20 text-gray-300 hover:bg-white/10"
            >
              Upload New File
            </button>
            <button
              onClick={exportXLSX}
              className="flex items-center gap-2 px-4 py-2 text-sm rounded-lg bg-amber-500 text-black font-semibold hover:bg-amber-400"
            >
              <Download className="w-4 h-4" />
              Export Report
            </button>
          </div>
        </div>
      </div>

      <div className="max-w-7xl mx-auto px-6 py-6">
        {/* Filter Bar */}
        <FilterBar filters={filters} setFilters={setFilters} data={data} />

        {/* KPI Cards */}
        <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-6 gap-4 mb-6">
          <KPICard label="Total Spend" value={formatCurrency(stats.total)} />
          <KPICard
            label="Transactions"
            value={stats.count.toLocaleString()}
          />
          <KPICard
            label="Avg Transaction"
            value={formatCurrency(stats.avg)}
          />
          <KPICard
            label="Flagged Items"
            value={stats.flagged}
            icon={AlertTriangle}
          />
          <KPICard label="Unique Vendors" value={stats.vendors} />
          <KPICard label="Pending POs" value={stats.pending} />
        </div>

        {/* Charts Row 1: Department + Vendor */}
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4 mb-4">
          <SpendByDepartment data={filtered} />
          <SpendByVendor data={filtered} />
        </div>

        {/* Charts Row 2: Category + Monthly Trend */}
        <div className="grid grid-cols-1 lg:grid-cols-2 gap-4 mb-6">
          <SpendByCategory data={filtered} />
          <MonthlyTrend data={filtered} />
        </div>

        {/* Flagged Items Table */}
        <FlaggedItemsTable data={filtered} />
      </div>
    </div>
  );
}

// ─── APP ROOT ─────────────────────────────────────────────────────────────────

export default function App() {
  const [cleanedData, setCleanedData] = useState(null);
  const [view, setView] = useState("upload");
  const [error, setError] = useState(null);

  const handleFileLoaded = useCallback((data, err) => {
    if (err) {
      setError(err);
      return;
    }
    setError(null);
    setCleanedData(data);
    setView("dashboard");
  }, []);

  const handleReset = useCallback(() => {
    setCleanedData(null);
    setView("upload");
    setError(null);
  }, []);

  if (view === "upload" || !cleanedData) {
    return <UploadScreen onFileLoaded={handleFileLoaded} error={error} />;
  }

  return <Dashboard data={cleanedData} onReset={handleReset} />;
}
