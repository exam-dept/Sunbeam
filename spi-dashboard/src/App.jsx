import React, { useState, useMemo, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import {
  LineChart, Line, BarChart, Bar, PieChart, Pie, Cell, XAxis, YAxis,
  CartesianGrid, Tooltip, ResponsiveContainer, Legend, ReferenceLine
} from "recharts";
import {
  Upload, FileSpreadsheet, ChevronRight, Search, Settings as SettingsIcon,
  LayoutDashboard, Users, Layers, BookOpen, UserSquare2, TrendingUp,
  AlertTriangle, Trophy, FileText, Maximize2, X, RotateCcw, ArrowUp,
  ArrowDown, Minus, ChevronDown, Download, Printer, Trash2, CheckCircle2,
  Info, Star, Sparkles, Target, Filter as FilterIcon, ArrowLeft
} from "lucide-react";

/* ============================================================================
   TOKENS
============================================================================ */
const C = {
  navy: "#0B2A4A",
  navyDeep: "#071B32",
  navySoft: "#13375C",
  teal: "#0E9C9C",
  tealSoft: "#E4F5F5",
  green: "#3C9A5F",
  greenSoft: "#E7F5EC",
  amber: "#C98A1D",
  amberSoft: "#FBF0DC",
  red: "#C1503F",
  redSoft: "#FBE9E6",
  bg: "#F5F7FA",
  card: "#FFFFFF",
  border: "#E3E7EE",
  text: "#131A24",
  subtext: "#65707D",
  faint: "#98A2AF",
  blueLight: "#EAF2FB",
};

const FONT = `-apple-system, BlinkMacSystemFont, "Segoe UI", "Manrope", Roboto, Helvetica, Arial, sans-serif`;
const NUMFONT = `"Segoe UI", ${FONT}`;

const SUBJECTS = ["English", "Hindi", "Mathematics", "Science", "Social Science", "Computer Science"];
const CLASS_LIST = ["VI", "VII", "VIII", "IX", "X", "XI", "XII"];
const SECTIONS = ["A", "B", "C"];
const TESTS = ["Test 1", "Test 2"];

const FIRST_NAMES = ["Aarav","Vivaan","Aditya","Vihaan","Arjun","Sai","Reyansh","Krishna","Ishaan","Rohan",
  "Ananya","Diya","Saanvi","Aadhya","Kiara","Myra","Pari","Anika","Riya","Ira",
  "Kabir","Aryan","Dhruv","Rudra","Yash","Karan","Neel","Om","Shaurya","Veer",
  "Priya","Sneha","Tanvi","Meera","Isha","Naina","Simran","Aisha","Zara","Anaya"];
const LAST_NAMES = ["Sharma","Verma","Gupta","Singh","Yadav","Mishra","Tiwari","Pandey","Chauhan","Rathore",
  "Agarwal","Kapoor","Malhotra","Joshi","Nair","Reddy","Iyer","Chatterjee","Bose","Dutta"];

/* ============================================================================
   HELPERS — stats & data shaping
============================================================================ */
function seededRandom(seed) {
  let s = seed % 2147483647;
  if (s <= 0) s += 2147483646;
  return function () {
    s = (s * 16807) % 2147483647;
    return (s - 1) / 2147483646;
  };
}

function genDemoRecords() {
  const rnd = seededRandom(42);
  const records = [];
  let sid = 1000;
  CLASS_LIST.forEach((cls, ci) => {
    SECTIONS.forEach((sec, si) => {
      // section-level baseline ability skew so sections differ meaningfully
      const sectionBase = 58 + ci * 1.5 + (si === 0 ? 6 : si === 1 ? 0 : -6) + rnd() * 4;
      const studentsInSection = 10 + Math.floor(rnd() * 4);
      for (let s = 0; s < studentsInSection; s++) {
        sid += 1;
        const name = `${FIRST_NAMES[Math.floor(rnd() * FIRST_NAMES.length)]} ${LAST_NAMES[Math.floor(rnd() * LAST_NAMES.length)]}`;
        const studentAbility = sectionBase + (rnd() - 0.5) * 34;
        const studentTrend = (rnd() - 0.42) * 14; // improvement/decline tendency test1->test2
        SUBJECTS.forEach((subj) => {
          const subjSkew = (rnd() - 0.5) * 10;
          TESTS.forEach((test, ti) => {
            const maxMarks = 100;
            const noise = (rnd() - 0.5) * 16;
            const trendComponent = ti === 1 ? studentTrend : 0;
            let pct = studentAbility + subjSkew + noise + trendComponent;
            pct = Math.max(4, Math.min(99, pct));
            const marks = Math.round((pct / 100) * maxMarks);
            records.push({
              studentId: `S${sid}`,
              studentName: name,
              class: cls,
              section: sec,
              subject: subj,
              test,
              maxMarks,
              marksObtained: marks,
            });
          });
        });
      }
    });
  });
  return records;
}

// natural sort helper for test names (Test 1, Test 2, Half Yearly...)
function testOrderKey(name) {
  const known = ["test 1", "periodic test 1", "test 2", "periodic test 2", "half yearly", "test 3", "test 4", "annual exam", "final exam"];
  const idx = known.indexOf(String(name).toLowerCase().trim());
  if (idx >= 0) return idx;
  const m = String(name).match(/\d+/);
  return m ? 50 + parseInt(m[0], 10) : 99;
}

function uniqueSorted(arr, keyFn) {
  const seen = new Map();
  arr.forEach((v) => { if (!seen.has(v)) seen.set(v, v); });
  const list = Array.from(seen.keys());
  if (keyFn) list.sort((a, b) => keyFn(a) - keyFn(b));
  else list.sort();
  return list;
}

function pct(n, d) {
  if (!d) return null;
  return (n / d) * 100;
}
function round1(n) {
  if (n === null || n === undefined || isNaN(n)) return null;
  return Math.round(n * 10) / 10;
}
function fmtPct(n) {
  if (n === null || n === undefined || isNaN(n)) return "—";
  return `${round1(n)}%`;
}
function fmtPP(n) {
  if (n === null || n === undefined || isNaN(n)) return "—";
  const r = round1(n);
  const sign = r > 0 ? "+" : "";
  return `${sign}${r} pp`;
}

/* Build nested aggregation: studentId -> { info, byTest: {test:{marks,max,bySubject}} } */
function buildStudentIndex(records) {
  const idx = new Map();
  records.forEach((r) => {
    if (!idx.has(r.studentId)) {
      idx.set(r.studentId, {
        studentId: r.studentId,
        studentName: r.studentName,
        class: r.class,
        section: r.section,
        byTest: {},
      });
    }
    const st = idx.get(r.studentId);
    if (!st.byTest[r.test]) st.byTest[r.test] = { marks: 0, max: 0, bySubject: {} };
    st.byTest[r.test].marks += r.marksObtained;
    st.byTest[r.test].max += r.maxMarks;
    st.byTest[r.test].bySubject[r.subject] = {
      marks: r.marksObtained, max: r.maxMarks, pct: pct(r.marksObtained, r.maxMarks),
    };
  });
  return idx;
}

function studentTestPct(student, test) {
  const t = student.byTest[test];
  if (!t) return null;
  return pct(t.marks, t.max);
}

function studentTests(student, allTestsSorted) {
  return allTestsSorted.filter((t) => student.byTest[t]);
}

function studentLatestPrev(student, allTestsSorted) {
  const avail = studentTests(student, allTestsSorted);
  if (avail.length === 0) return { latest: null, prev: null };
  const latest = avail[avail.length - 1];
  const prev = avail.length > 1 ? avail[avail.length - 2] : null;
  return { latest, prev };
}

/* ============================================================================
   COLUMN AUTO-DETECTION
============================================================================ */
const FIELD_KEYWORDS = {
  studentId: ["admission", "roll", "id", "adm no", "regno", "reg no", "student id"],
  studentName: ["student name", "name of student", "name"],
  class: ["class", "grade", "std", "standard"],
  section: ["section", "sec", "division"],
  subject: ["subject", "subj"],
  test: ["test", "exam", "term", "assessment"],
  maxMarks: ["max marks", "maximum marks", "max", "out of", "total marks"],
  marksObtained: ["marks obtained", "obtained", "marks", "score"],
};

function scoreHeader(header, keywords) {
  const h = String(header).toLowerCase().trim();
  let best = 0;
  keywords.forEach((k) => {
    if (h === k) best = Math.max(best, 100);
    else if (h.includes(k)) best = Math.max(best, 70);
  });
  return best;
}

function autoDetectMapping(headers) {
  const mapping = {};
  const usedHeaders = new Set();
  Object.entries(FIELD_KEYWORDS).forEach(([field, keywords]) => {
    let bestHeader = null, bestScore = 0;
    headers.forEach((h) => {
      if (usedHeaders.has(h)) return;
      const sc = scoreHeader(h, keywords);
      if (sc > bestScore) { bestScore = sc; bestHeader = h; }
    });
    // marks vs max marks collision: prefer distinct headers
    if (bestHeader && bestScore >= 60) {
      mapping[field] = bestHeader;
      usedHeaders.add(bestHeader);
    } else {
      mapping[field] = null;
    }
  });
  return mapping;
}

function parseWorkbookToRows(workbook) {
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const json = XLSX.utils.sheet_to_json(sheet, { defval: "" });
  return json;
}

/* trim a 2D array to its used range (drop fully-empty trailing rows/cols) */
function trimToUsedRange(rows2D) {
  let lastRow = -1, lastCol = -1;
  rows2D.forEach((row, i) => {
    row.forEach((cell, j) => {
      if (cell !== null && cell !== undefined && String(cell).trim() !== "") {
        if (i > lastRow) lastRow = i;
        if (j > lastCol) lastCol = j;
      }
    });
  });
  if (lastRow < 0 || lastCol < 0) return [];
  return rows2D.slice(0, lastRow + 1).map((row) => row.slice(0, lastCol + 1));
}

/* split a sheet's rows into AI-sized chunks, repeating the leading header rows in each chunk */
function chunkSheetRows(rows2D, headerRowCount = 8, chunkSize = 250) {
  const header = rows2D.slice(0, headerRowCount);
  const body = rows2D.slice(headerRowCount);
  if (body.length === 0) return [rows2D];
  const chunks = [];
  for (let i = 0; i < body.length; i += chunkSize) {
    chunks.push([...header, ...body.slice(i, i + chunkSize)]);
  }
  return chunks;
}

async function smartImportWorkbook(file, onProgress) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(new Uint8Array(buf), { type: "array" });
  const allRecords = [];
  const sheetNames = wb.SheetNames;

  for (let s = 0; s < sheetNames.length; s++) {
    const sheetName = sheetNames[s];
    const ws = wb.Sheets[sheetName];
    const raw2D = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true });
    const trimmed = trimToUsedRange(raw2D);
    if (trimmed.length < 2) continue; // essentially empty sheet

    const chunks = chunkSheetRows(trimmed);
    for (let c = 0; c < chunks.length; c++) {
      onProgress(`Reading "${sheetName}" (sheet ${s + 1}/${sheetNames.length}, part ${c + 1}/${chunks.length})…`);
      try {
        const res = await fetch("/api/parse-sheet", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ sheetName, rows: chunks[c] }),
        });
        const data = await res.json();
        if (res.ok && Array.isArray(data.records)) {
          data.records.forEach((r) => {
            if (r.studentName && r.marksObtained !== undefined && r.marksObtained !== null) {
              allRecords.push({
                studentId: String(r.studentId || r.studentName),
                studentName: String(r.studentName),
                class: String(r.class || "—"),
                section: String(r.section || "—"),
                subject: String(r.subject || "General"),
                test: String(r.test || "Test 1"),
                maxMarks: Number(r.maxMarks) || 100,
                marksObtained: Number(r.marksObtained),
              });
            }
          });
        }
      } catch (e) {
        // continue with other chunks even if one fails
      }
    }
  }
  return allRecords;
}

function rowsToRecords(rows, mapping) {
  const records = [];
  const errors = [];
  rows.forEach((row, i) => {
    const get = (field) => (mapping[field] ? row[mapping[field]] : undefined);
    const studentName = String(get("studentName") ?? "").trim();
    const marksRaw = get("marksObtained");
    const maxRaw = get("maxMarks");
    if (!studentName && marksRaw === undefined) return; // skip blank rows
    if (marksRaw === "" || marksRaw === undefined || marksRaw === null) return;
    const marks = parseFloat(marksRaw);
    const max = maxRaw !== undefined && maxRaw !== "" ? parseFloat(maxRaw) : 100;
    if (isNaN(marks) || isNaN(max) || max <= 0) { errors.push(i); return; }
    records.push({
      studentId: String(get("studentId") ?? studentName ?? `row-${i}`).trim() || `row-${i}`,
      studentName: studentName || `Student ${i + 1}`,
      class: String(get("class") ?? "—").trim() || "—",
      section: String(get("section") ?? "—").trim() || "—",
      subject: String(get("subject") ?? "General").trim() || "General",
      test: String(get("test") ?? "Test 1").trim() || "Test 1",
      maxMarks: max,
      marksObtained: marks,
    });
  });
  return { records, errors };
}

/* ============================================================================
   SMALL UI PRIMITIVES
============================================================================ */
function StatusDot({ level }) {
  const map = {
    good: C.green, monitor: C.amber, warn: "#D97706", critical: C.red,
  };
  return <span style={{ width: 8, height: 8, borderRadius: 999, background: map[level] || C.faint, display: "inline-block" }} />;
}

function TrendArrow({ value, size = 14 }) {
  if (value === null || value === undefined || isNaN(value)) return <Minus size={size} color={C.faint} />;
  if (value > 0.5) return <ArrowUp size={size} color={C.green} />;
  if (value < -0.5) return <ArrowDown size={size} color={C.red} />;
  return <Minus size={size} color={C.subtext} />;
}

function Pill({ children, tone = "neutral" }) {
  const tones = {
    neutral: { bg: "#EEF1F5", fg: C.subtext },
    good: { bg: C.greenSoft, fg: C.green },
    warn: { bg: C.amberSoft, fg: C.amber },
    bad: { bg: C.redSoft, fg: C.red },
    info: { bg: C.tealSoft, fg: C.teal },
  };
  const t = tones[tone] || tones.neutral;
  return (
    <span style={{
      background: t.bg, color: t.fg, fontSize: 11.5, fontWeight: 700,
      padding: "3px 9px", borderRadius: 999, letterSpacing: 0.2, whiteSpace: "nowrap",
    }}>{children}</span>
  );
}

function Card({ children, style, onClick, hoverable }) {
  const [hover, setHover] = useState(false);
  return (
    <div
      onClick={onClick}
      onMouseEnter={() => setHover(true)}
      onMouseLeave={() => setHover(false)}
      style={{
        background: C.card, border: `1px solid ${C.border}`, borderRadius: 14,
        boxShadow: hover && hoverable ? "0 6px 20px rgba(11,42,74,0.10)" : "0 1px 2px rgba(11,42,74,0.04)",
        transition: "box-shadow .15s ease, transform .15s ease",
        transform: hover && hoverable ? "translateY(-2px)" : "none",
        cursor: onClick ? "pointer" : "default",
        ...style,
      }}
    >{children}</div>
  );
}

function KpiCard({ icon, label, value, sub, tone }) {
  const toneColor = { navy: C.navy, teal: C.teal, green: C.green, amber: C.amber, red: C.red }[tone] || C.navy;
  return (
    <Card style={{ padding: "16px 18px", minWidth: 0 }}>
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 10 }}>
        <span style={{ fontSize: 11.5, fontWeight: 700, color: C.subtext, textTransform: "uppercase", letterSpacing: 0.5 }}>{label}</span>
        <div style={{ width: 26, height: 26, borderRadius: 8, background: `${toneColor}14`, display: "flex", alignItems: "center", justifyContent: "center" }}>
          {React.cloneElement(icon, { size: 14, color: toneColor })}
        </div>
      </div>
      <div style={{ fontSize: 24, fontWeight: 800, color: C.text, fontFamily: NUMFONT, fontVariantNumeric: "tabular-nums", lineHeight: 1.1 }}>{value}</div>
      {sub && <div style={{ fontSize: 12, color: C.subtext, marginTop: 5 }}>{sub}</div>}
    </Card>
  );
}

function SectionTitle({ eyebrow, title, right }) {
  return (
    <div style={{ display: "flex", alignItems: "flex-end", justifyContent: "space-between", marginBottom: 14, flexWrap: "wrap", gap: 10 }}>
      <div>
        {eyebrow && <div style={{ fontSize: 11, fontWeight: 700, color: C.teal, textTransform: "uppercase", letterSpacing: 0.8, marginBottom: 3 }}>{eyebrow}</div>}
        <div style={{ fontSize: 18, fontWeight: 800, color: C.navy }}>{title}</div>
      </div>
      {right}
    </div>
  );
}

function EmptyState({ icon, text }) {
  return (
    <div style={{ padding: "40px 20px", textAlign: "center", color: C.faint }}>
      <div style={{ display: "flex", justifyContent: "center", marginBottom: 8 }}>{icon}</div>
      <div style={{ fontSize: 13 }}>{text}</div>
    </div>
  );
}

function Th({ children, align }) {
  return <th style={{ textAlign: align || "left", padding: "9px 12px", fontSize: 11, fontWeight: 700, color: C.subtext, textTransform: "uppercase", letterSpacing: 0.4, borderBottom: `1px solid ${C.border}`, whiteSpace: "nowrap" }}>{children}</th>;
}
function Td({ children, align, bold }) {
  return <td style={{ textAlign: align || "left", padding: "10px 12px", fontSize: 13, color: bold ? C.text : "#39424E", fontWeight: bold ? 700 : 500, borderBottom: `1px solid ${C.border}` }}>{children}</td>;
}

const CHART_TOOLTIP_STYLE = {
  background: C.navyDeep, border: "none", borderRadius: 10, color: "#fff", fontSize: 12.5, padding: "8px 12px",
};

/* ============================================================================
   FILTER BAR
============================================================================ */
function Select({ value, onChange, options, placeholder }) {
  return (
    <div style={{ position: "relative" }}>
      <select
        value={value ?? ""}
        onChange={(e) => onChange(e.target.value || null)}
        style={{
          appearance: "none", WebkitAppearance: "none", background: "#fff",
          border: `1px solid ${C.border}`, borderRadius: 9, padding: "8px 30px 8px 12px",
          fontSize: 13, fontWeight: 600, color: value ? C.text : C.faint, cursor: "pointer",
          minWidth: 108,
        }}
      >
        <option value="">{placeholder}</option>
        {options.map((o) => <option key={o} value={o}>{o}</option>)}
      </select>
      <ChevronDown size={13} style={{ position: "absolute", right: 10, top: 10, pointerEvents: "none", color: C.faint }} />
    </div>
  );
}

function FilterBar({ filters, setFilters, options, onReset, compact }) {
  return (
    <div style={{
      display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center",
      background: C.card, border: `1px solid ${C.border}`, borderRadius: 12, padding: 10,
    }}>
      <div style={{ display: "flex", alignItems: "center", gap: 6, color: C.subtext, fontSize: 12, fontWeight: 700, paddingLeft: 4 }}>
        <FilterIcon size={13} /> Filters
      </div>
      <Select placeholder="Class" value={filters.class} options={options.classes} onChange={(v) => setFilters((f) => ({ ...f, class: v, section: null }))} />
      <Select placeholder="Section" value={filters.section} options={options.sections} onChange={(v) => setFilters((f) => ({ ...f, section: v }))} />
      <Select placeholder="Subject" value={filters.subject} options={options.subjects} onChange={(v) => setFilters((f) => ({ ...f, subject: v }))} />
      <Select placeholder="Test" value={filters.test} options={options.tests} onChange={(v) => setFilters((f) => ({ ...f, test: v }))} />
      <button onClick={onReset} style={{
        display: "flex", alignItems: "center", gap: 5, marginLeft: "auto", background: "none",
        border: `1px solid ${C.border}`, borderRadius: 9, padding: "8px 12px", fontSize: 12.5,
        fontWeight: 700, color: C.subtext, cursor: "pointer",
      }}>
        <RotateCcw size={12} /> Reset
      </button>
    </div>
  );
}

/* ============================================================================
   UPLOAD SCREEN
============================================================================ */
function UploadScreen({ onData, onUseDemo, onSmartImport, error, setError, aiImporting, aiProgress }) {
  const [dragging, setDragging] = useState(false);
  const inputRef = useRef(null);
  const aiInputRef = useRef(null);

  const handleFile = useCallback((file) => {
    if (!file) return;
    setError(null);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = XLSX.read(data, { type: "array" });
        const rows = parseWorkbookToRows(wb);
        if (!rows.length) { setError("The file appears to be empty."); return; }
        const headers = Object.keys(rows[0]);
        const mapping = autoDetectMapping(headers);
        onData({ rows, headers, mapping, fileName: file.name });
      } catch (err) {
        setError("Could not read this file. Please upload a valid .xlsx, .xls or .csv file.");
      }
    };
    reader.readAsArrayBuffer(file);
  }, [onData, setError]);

  if (aiImporting) {
    return (
      <div style={{ minHeight: "100%", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", padding: "48px 20px" }}>
        <div style={{ width: 46, height: 46, borderRadius: 999, border: `3px solid ${C.border}`, borderTopColor: C.teal, animation: "spi-spin 0.8s linear infinite" }} />
        <style>{`@keyframes spi-spin { to { transform: rotate(360deg); } }`}</style>
        <div style={{ marginTop: 18, fontWeight: 700, color: C.navy, fontSize: 14.5 }}>Reading your file with AI…</div>
        <div style={{ marginTop: 6, color: C.subtext, fontSize: 12.5 }}>{aiProgress}</div>
      </div>
    );
  }

  return (
    <div style={{ minHeight: "100%", display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", padding: "48px 20px" }}>
      <div style={{ textAlign: "center", marginBottom: 30 }}>
        <div style={{
          width: 52, height: 52, borderRadius: 14, background: `linear-gradient(140deg, ${C.navy}, ${C.teal})`,
          display: "flex", alignItems: "center", justifyContent: "center", margin: "0 auto 16px",
          boxShadow: "0 8px 20px rgba(11,42,74,0.25)",
        }}>
          <LayoutDashboard size={24} color="#fff" />
        </div>
        <div style={{ fontSize: 12, fontWeight: 700, color: C.teal, letterSpacing: 1.2, textTransform: "uppercase", marginBottom: 6 }}>
          Student Achievement &nbsp;•&nbsp; Academic Progress &nbsp;•&nbsp; Class Analytics &nbsp;•&nbsp; Subject Analytics
        </div>
        <h1 style={{ fontSize: 30, fontWeight: 800, color: C.navy, margin: 0, letterSpacing: -0.5 }}>School Performance Intelligence Dashboard</h1>
        <div style={{ color: C.subtext, marginTop: 8, fontSize: 14.5 }}>Upload your marks sheet and get a complete interactive analytics dashboard — no formulas required.</div>
      </div>

      <div
        onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
        onDragLeave={() => setDragging(false)}
        onDrop={(e) => { e.preventDefault(); setDragging(false); handleFile(e.dataTransfer.files?.[0]); }}
        onClick={() => inputRef.current?.click()}
        style={{
          width: "100%", maxWidth: 560, border: `2px dashed ${dragging ? C.teal : C.border}`,
          borderRadius: 18, background: dragging ? C.tealSoft : "#fff", padding: "44px 24px",
          textAlign: "center", cursor: "pointer", transition: "all .15s ease",
        }}
      >
        <input ref={inputRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }}
          onChange={(e) => handleFile(e.target.files?.[0])} />
        <div style={{
          width: 54, height: 54, borderRadius: 999, background: C.blueLight, display: "flex",
          alignItems: "center", justifyContent: "center", margin: "0 auto 14px",
        }}>
          <Upload size={22} color={C.navy} />
        </div>
        <div style={{ fontWeight: 700, color: C.text, fontSize: 15 }}>Drop your Excel file here or click to upload</div>
        <div style={{ color: C.faint, fontSize: 12.5, marginTop: 6 }}>Supports .xlsx, .xls and .csv — student marks are processed locally in this session</div>
      </div>

      {error && (
        <div style={{ marginTop: 16, background: C.redSoft, color: C.red, padding: "10px 14px", borderRadius: 10, fontSize: 13, fontWeight: 600, maxWidth: 560, display: "flex", gap: 8, alignItems: "flex-start" }}>
          <AlertTriangle size={15} style={{ flexShrink: 0, marginTop: 1 }} /> {error}
        </div>
      )}

      <div style={{ marginTop: 22, display: "flex", alignItems: "center", gap: 14 }}>
        <div style={{ height: 1, width: 60, background: C.border }} />
        <span style={{ color: C.faint, fontSize: 12 }}>or</span>
        <div style={{ height: 1, width: 60, background: C.border }} />
      </div>
      <button onClick={onUseDemo} style={{
        marginTop: 18, background: C.navy, color: "#fff", border: "none", borderRadius: 10,
        padding: "11px 22px", fontSize: 13.5, fontWeight: 700, cursor: "pointer", display: "flex",
        alignItems: "center", gap: 8, boxShadow: "0 4px 14px rgba(11,42,74,0.25)",
      }}>
        <Sparkles size={15} /> Explore with demo data
      </button>

      {onSmartImport && (
        <div style={{ marginTop: 22, textAlign: "center" }}>
          <input ref={aiInputRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }}
            onChange={(e) => { onSmartImport(e.target.files?.[0]); e.target.value = ""; }} />
          <button onClick={() => aiInputRef.current?.click()} style={{
            background: "#fff", color: C.teal, border: `1px solid ${C.teal}`, borderRadius: 10,
            padding: "9px 18px", fontSize: 12.5, fontWeight: 700, cursor: "pointer", display: "inline-flex",
            alignItems: "center", gap: 7,
          }}>
            <Sparkles size={14} /> Smart Import with AI — for irregular / messy files
          </button>
          <div style={{ fontSize: 11, color: C.faint, marginTop: 6, maxWidth: 420 }}>
            Uses your connected AI reader for files with unusual layouts (merged headers, sub-component columns, typos). Slower and uses API credit — use the normal upload above when your file has simple column headers.
          </div>
        </div>
      )}

      <div style={{ marginTop: 24, display: "flex", gap: 22, color: C.faint, fontSize: 12, flexWrap: "wrap", justifyContent: "center", maxWidth: 560 }}>
        <div style={{ display: "flex", alignItems: "center", gap: 6 }}><CheckCircle2 size={13} /> Auto column detection</div>
        <div style={{ display: "flex", alignItems: "center", gap: 6 }}><CheckCircle2 size={13} /> Test 1 vs Test 2 progression</div>
        <div style={{ display: "flex", alignItems: "center", gap: 6 }}><CheckCircle2 size={13} /> Risk &amp; intervention detection</div>
      </div>
    </div>
  );
}

/* ============================================================================
   COLUMN MAPPING SCREEN
============================================================================ */
function MappingScreen({ headers, rows, mapping, setMapping, onBuild, onBack }) {
  const requiredOk = mapping.studentName && mapping.marksObtained;
  const preview = rows.slice(0, 6);
  const fields = [
    ["studentId", "Student ID / Roll No", false],
    ["studentName", "Student Name", true],
    ["class", "Class", false],
    ["section", "Section", false],
    ["subject", "Subject", false],
    ["test", "Test / Exam Name", false],
    ["maxMarks", "Maximum Marks", false],
    ["marksObtained", "Marks Obtained", true],
  ];
  return (
    <div style={{ padding: "32px 24px", maxWidth: 980, margin: "0 auto" }}>
      <div style={{ display: "flex", alignItems: "center", gap: 8, color: C.subtext, fontSize: 13, marginBottom: 6, cursor: "pointer" }} onClick={onBack}>
        <ArrowLeft size={14} /> Back to upload
      </div>
      <SectionTitle eyebrow="Step 2 of 3" title="Confirm column mapping" />
      <div style={{ color: C.subtext, fontSize: 13, marginBottom: 20 }}>
        We auto-detected these columns from your file. Review and adjust any that look wrong, then build your dashboard.
      </div>

      <Card style={{ padding: 18, marginBottom: 18 }}>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(220px,1fr))", gap: 14 }}>
          {fields.map(([field, label, required]) => (
            <div key={field}>
              <div style={{ fontSize: 12, fontWeight: 700, color: C.text, marginBottom: 5 }}>
                {label} {required && <span style={{ color: C.red }}>*</span>}
              </div>
              <select
                value={mapping[field] ?? ""}
                onChange={(e) => setMapping((m) => ({ ...m, [field]: e.target.value || null }))}
                style={{ width: "100%", border: `1px solid ${C.border}`, borderRadius: 8, padding: "8px 10px", fontSize: 13, color: C.text, background: "#fff" }}
              >
                <option value="">— Not in file —</option>
                {headers.map((h) => <option key={h} value={h}>{h}</option>)}
              </select>
            </div>
          ))}
        </div>
      </Card>

      <div style={{ fontSize: 12, fontWeight: 700, color: C.subtext, textTransform: "uppercase", letterSpacing: 0.5, marginBottom: 8 }}>Data validation preview</div>
      <Card style={{ padding: 0, overflow: "auto", marginBottom: 20 }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead><tr>{headers.map((h) => <Th key={h}>{h}</Th>)}</tr></thead>
          <tbody>
            {preview.map((r, i) => (
              <tr key={i}>{headers.map((h) => <Td key={h}>{String(r[h])}</Td>)}</tr>
            ))}
          </tbody>
        </table>
      </Card>

      {!requiredOk && (
        <div style={{ background: C.amberSoft, color: C.amber, padding: "10px 14px", borderRadius: 10, fontSize: 13, fontWeight: 600, marginBottom: 16, display: "flex", gap: 8 }}>
          <Info size={15} /> Please map at least Student Name and Marks Obtained to continue.
        </div>
      )}

      <button
        disabled={!requiredOk}
        onClick={onBuild}
        style={{
          background: requiredOk ? C.navy : "#B9C2CD", color: "#fff", border: "none", borderRadius: 10,
          padding: "12px 26px", fontSize: 14, fontWeight: 700, cursor: requiredOk ? "pointer" : "not-allowed",
          display: "flex", alignItems: "center", gap: 8,
        }}
      >
        Build My Dashboard <ChevronRight size={16} />
      </button>
    </div>
  );
}

/* ============================================================================
   SIDEBAR
============================================================================ */
const NAV_ITEMS = [
  { key: "overview", label: "School Overview", icon: LayoutDashboard },
  { key: "class", label: "Class Performance", icon: Layers },
  { key: "section", label: "Section Analysis", icon: Users },
  { key: "subject", label: "Subject Analysis", icon: BookOpen },
  { key: "student", label: "Student Performance", icon: UserSquare2 },
  { key: "progress", label: "Progress Analysis", icon: TrendingUp },
  { key: "intervention", label: "Intervention", icon: AlertTriangle },
  { key: "toppers", label: "Toppers", icon: Trophy },
  { key: "reports", label: "Reports", icon: FileText },
  { key: "settings", label: "Settings", icon: SettingsIcon },
];

function Sidebar({ active, setActive, schoolName, isDemo, onNewUpload }) {
  return (
    <div style={{
      width: 232, flexShrink: 0, background: C.navyDeep, height: "100%", display: "flex",
      flexDirection: "column", padding: "18px 12px", color: "#fff",
    }}>
      <div style={{ display: "flex", alignItems: "center", gap: 10, padding: "4px 8px 18px" }}>
        <div style={{ width: 32, height: 32, borderRadius: 9, background: `linear-gradient(140deg, ${C.teal}, #14C4C4)`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
          <LayoutDashboard size={16} color="#fff" />
        </div>
        <div style={{ minWidth: 0 }}>
          <div style={{ fontSize: 12.5, fontWeight: 800, whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>{schoolName}</div>
          <div style={{ fontSize: 10, color: "#8FA3B8", letterSpacing: 0.3 }}>Performance Intelligence</div>
        </div>
      </div>

      <div style={{ display: "flex", flexDirection: "column", gap: 2, flex: 1, overflowY: "auto" }}>
        {NAV_ITEMS.map((item) => {
          const Icon = item.icon;
          const isActive = active === item.key;
          return (
            <button key={item.key} onClick={() => setActive(item.key)} style={{
              display: "flex", alignItems: "center", gap: 10, padding: "9px 12px", borderRadius: 9,
              background: isActive ? "rgba(255,255,255,0.1)" : "transparent", border: "none",
              color: isActive ? "#fff" : "#AEC0D2", cursor: "pointer", fontSize: 13, fontWeight: isActive ? 700 : 500,
              textAlign: "left", borderLeft: isActive ? `3px solid ${C.teal}` : "3px solid transparent",
            }}>
              <Icon size={15} /> {item.label}
            </button>
          );
        })}
      </div>

      <div style={{ borderTop: "1px solid rgba(255,255,255,0.1)", paddingTop: 12, marginTop: 8 }}>
        {isDemo && <div style={{ fontSize: 10.5, color: C.amber, background: "rgba(201,138,29,0.18)", padding: "5px 8px", borderRadius: 7, marginBottom: 8, fontWeight: 700, textAlign: "center" }}>DEMO DATA ACTIVE</div>}
        <button onClick={onNewUpload} style={{
          width: "100%", display: "flex", alignItems: "center", justifyContent: "center", gap: 7,
          background: "rgba(255,255,255,0.06)", border: "1px solid rgba(255,255,255,0.12)", color: "#fff",
          borderRadius: 8, padding: "8px 10px", fontSize: 12, fontWeight: 700, cursor: "pointer",
        }}>
          <Upload size={13} /> Upload new file
        </button>
      </div>
    </div>
  );
}

/* ============================================================================
   CHARTS
============================================================================ */
function ProgressionChart({ data, benchmark }) {
  if (!data.length) return <EmptyState icon={<TrendingUp size={22} />} text="No progression data available for this selection." />;
  return (
    <ResponsiveContainer width="100%" height={260}>
      <LineChart data={data} margin={{ top: 8, right: 18, left: -14, bottom: 0 }}>
        <CartesianGrid stroke={C.border} vertical={false} />
        <XAxis dataKey="test" tick={{ fontSize: 12, fill: C.subtext }} axisLine={{ stroke: C.border }} tickLine={false} />
        <YAxis tick={{ fontSize: 12, fill: C.subtext }} axisLine={false} tickLine={false} domain={[0, 100]} />
        <Tooltip contentStyle={CHART_TOOLTIP_STYLE} formatter={(v) => [`${round1(v)}%`, ""]} />
        {benchmark != null && <ReferenceLine y={benchmark} stroke={C.faint} strokeDasharray="4 4" label={{ value: `Benchmark ${round1(benchmark)}%`, fontSize: 10, fill: C.faint, position: "insideTopRight" }} />}
        <Line type="monotone" dataKey="value" name="Average %" stroke={C.teal} strokeWidth={3} dot={{ r: 4, fill: C.teal }} activeDot={{ r: 6 }} />
      </LineChart>
    </ResponsiveContainer>
  );
}

function ClassBarChart({ data, onBarClick }) {
  if (!data.length) return <EmptyState icon={<Layers size={22} />} text="No class data available." />;
  return (
    <ResponsiveContainer width="100%" height={280}>
      <BarChart data={data} margin={{ top: 8, right: 12, left: -14, bottom: 0 }}>
        <CartesianGrid stroke={C.border} vertical={false} />
        <XAxis dataKey="label" tick={{ fontSize: 11.5, fill: C.subtext }} axisLine={{ stroke: C.border }} tickLine={false} />
        <YAxis tick={{ fontSize: 12, fill: C.subtext }} axisLine={false} tickLine={false} domain={[0, 100]} />
        <Tooltip contentStyle={CHART_TOOLTIP_STYLE} formatter={(v) => [`${round1(v)}%`, "Average"]} />
        <Bar dataKey="value" radius={[6, 6, 0, 0]} cursor={onBarClick ? "pointer" : "default"} onClick={(d) => onBarClick && onBarClick(d)}>
          {data.map((d, i) => <Cell key={i} fill={d.value >= 75 ? C.green : d.value >= 55 ? C.teal : d.value >= 40 ? C.amber : C.red} />)}
        </Bar>
      </BarChart>
    </ResponsiveContainer>
  );
}

function SubjectRankChart({ data }) {
  if (!data.length) return <EmptyState icon={<BookOpen size={22} />} text="No subject data available." />;
  return (
    <ResponsiveContainer width="100%" height={Math.max(220, data.length * 38)}>
      <BarChart data={data} layout="vertical" margin={{ top: 4, right: 24, left: 8, bottom: 0 }}>
        <CartesianGrid stroke={C.border} horizontal={false} />
        <XAxis type="number" domain={[0, 100]} tick={{ fontSize: 11, fill: C.subtext }} axisLine={false} tickLine={false} />
        <YAxis type="category" dataKey="label" width={118} tick={{ fontSize: 12, fill: C.text, fontWeight: 600 }} axisLine={false} tickLine={false} />
        <Tooltip contentStyle={CHART_TOOLTIP_STYLE} formatter={(v) => [`${round1(v)}%`, "Average"]} />
        <Bar dataKey="value" radius={[0, 6, 6, 0]} barSize={18}>
          {data.map((d, i) => <Cell key={i} fill={d.value >= 70 ? C.teal : d.value >= 50 ? C.navySoft : C.red} />)}
        </Bar>
      </BarChart>
    </ResponsiveContainer>
  );
}

function PassDonut({ passCount, failCount }) {
  const total = passCount + failCount;
  const data = [{ name: "Pass", value: passCount }, { name: "Fail", value: failCount }];
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 18 }}>
      <ResponsiveContainer width={150} height={150}>
        <PieChart>
          <Pie data={data} dataKey="value" innerRadius={44} outerRadius={68} startAngle={90} endAngle={-270} stroke="none">
            <Cell fill={C.teal} /><Cell fill="#DCE2E9" />
          </Pie>
          <Tooltip contentStyle={CHART_TOOLTIP_STYLE} formatter={(v, n) => [`${v} students`, n]} />
        </PieChart>
      </ResponsiveContainer>
      <div>
        <div style={{ fontSize: 26, fontWeight: 800, color: C.navy, fontFamily: NUMFONT }}>{total ? round1((passCount / total) * 100) : 0}%</div>
        <div style={{ fontSize: 12, color: C.subtext, marginBottom: 8 }}>Pass rate</div>
        <div style={{ display: "flex", gap: 6, alignItems: "center", fontSize: 12, color: C.text }}><StatusDot level="good" /> Pass — {passCount}</div>
        <div style={{ display: "flex", gap: 6, alignItems: "center", fontSize: 12, color: C.text, marginTop: 3 }}><span style={{ width: 8, height: 8, borderRadius: 999, background: "#DCE2E9", display: "inline-block" }} /> Fail — {failCount}</div>
      </div>
    </div>
  );
}

/* ============================================================================
   MAIN APP
============================================================================ */
export default function App() {
  const [stage, setStage] = useState("upload"); // upload | mapping | dashboard
  const [uploadCtx, setUploadCtx] = useState(null); // {rows, headers, mapping, fileName}
  const [records, setRecords] = useState([]);
  const [isDemo, setIsDemo] = useState(false);
  const [uploadError, setUploadError] = useState(null);
  const [aiImporting, setAiImporting] = useState(false);
  const [aiProgress, setAiProgress] = useState("");

  const [active, setActive] = useState("overview");
  const [filters, setFilters] = useState({ class: null, section: null, subject: null, test: null, student: null });
  const [search, setSearch] = useState("");
  const [selectedStudentId, setSelectedStudentId] = useState(null);
  const [presentation, setPresentation] = useState(false);

  const [settings, setSettings] = useState({
    schoolName: "SUNBEAM SCHOOL MUGHALSARAI",
    session: "2026–27",
    passMark: 33,
    distinctionThreshold: 90,
    riskThreshold: 40,
    declineThreshold: 10,
    benchmark: 60,
  });

  const [reportSections, setReportSections] = useState({
    overview: true, class: true, section: true, subject: true, student: false,
    progress: true, toppers: true, intervention: true,
  });

  /* ---------------- data intake ---------------- */
  const handleUploadData = (ctx) => { setUploadCtx(ctx); setStage("mapping"); };
  const useDemo = () => {
    setRecords(genDemoRecords());
    setIsDemo(true);
    setStage("dashboard");
    setActive("overview");
  };
  const buildFromMapping = () => {
    const { records: recs } = rowsToRecords(uploadCtx.rows, uploadCtx.mapping);
    setRecords(recs);
    setIsDemo(false);
    setStage("dashboard");
    setActive("overview");
  };
  const handleSmartImport = async (file) => {
    if (!file) return;
    setUploadError(null);
    setAiImporting(true);
    setAiProgress("Starting…");
    try {
      const records = await smartImportWorkbook(file, setAiProgress);
      if (!records.length) {
        setUploadError("The AI reader couldn't find any student marks in this file. Try the normal upload instead, or check the file isn't empty.");
        setAiImporting(false);
        return;
      }
      setRecords(records);
      setIsDemo(false);
      setAiImporting(false);
      setStage("dashboard");
      setActive("overview");
    } catch (err) {
      setUploadError("Smart Import failed: " + (err?.message || "unknown error") + ". Make sure ANTHROPIC_API_KEY is set in your Vercel project settings.");
      setAiImporting(false);
    }
  };

  const resetToUpload = () => {
    setStage("upload"); setUploadCtx(null); setRecords([]); setIsDemo(false);
    setFilters({ class: null, section: null, subject: null, test: null, student: null });
    setSelectedStudentId(null); setUploadError(null);
  };

  /* ---------------- derived: full dataset options ---------------- */
  const allTests = useMemo(() => uniqueSorted(records.map((r) => r.test), testOrderKey), [records]);
  const allClasses = useMemo(() => uniqueSorted(records.map((r) => r.class)), [records]);
  const allSubjects = useMemo(() => uniqueSorted(records.map((r) => r.subject)), [records]);

  const filterOptions = useMemo(() => {
    const inClass = filters.class ? records.filter((r) => r.class === filters.class) : records;
    return {
      classes: allClasses,
      sections: uniqueSorted(inClass.map((r) => r.section)),
      subjects: allSubjects,
      tests: allTests,
    };
  }, [records, filters.class, allClasses, allSubjects, allTests]);

  const filteredRecords = useMemo(() => {
    return records.filter((r) =>
      (!filters.class || r.class === filters.class) &&
      (!filters.section || r.section === filters.section) &&
      (!filters.subject || r.subject === filters.subject) &&
      (!filters.test || r.test === filters.test)
    );
  }, [records, filters]);

  const studentIndex = useMemo(() => buildStudentIndex(filteredRecords), [filteredRecords]);
  const studentIndexFull = useMemo(() => buildStudentIndex(records), [records]);
  const students = useMemo(() => Array.from(studentIndex.values()), [studentIndex]);

  const resetFilters = () => setFilters({ class: null, section: null, subject: null, test: null, student: null });

  /* ---------------- aggregates ---------------- */
  const summary = useMemo(() => {
    let marksSum = 0, maxSum = 0, passCount = 0, distinctionCount = 0, riskCount = 0;
    let topStudent = null;
    const testTotals = {}; // test -> {marks,max}
    students.forEach((st) => {
      const { latest } = studentLatestPrev(st, allTests);
      if (!latest) return;
      const p = studentTestPct(st, latest);
      const t = st.byTest[latest];
      marksSum += t.marks; maxSum += t.max;
      if (p >= settings.passMark) passCount++;
      if (p >= settings.distinctionThreshold) distinctionCount++;
      if (p < settings.riskThreshold) riskCount++;
      if (!topStudent || p > topStudent.pct) topStudent = { name: st.studentName, pct: p, class: st.class, section: st.section };
      allTests.forEach((tn) => {
        const tt = st.byTest[tn];
        if (tt) {
          if (!testTotals[tn]) testTotals[tn] = { marks: 0, max: 0 };
          testTotals[tn].marks += tt.marks; testTotals[tn].max += tt.max;
        }
      });
    });
    const overallPct = pct(marksSum, maxSum);
    const testSeries = allTests.map((tn) => ({
      test: tn, value: testTotals[tn] ? round1(pct(testTotals[tn].marks, testTotals[tn].max)) : null,
    })).filter((d) => d.value !== null);
    const improvement = testSeries.length >= 2 ? testSeries[testSeries.length - 1].value - testSeries[0].value : null;
    return {
      studentCount: students.length, overallPct, passPct: pct(passCount, students.length),
      distinctionPct: pct(distinctionCount, students.length), riskCount, topStudent, testSeries, improvement,
    };
  }, [students, allTests, settings]);

  const classStats = useMemo(() => {
    const byClass = {};
    students.forEach((st) => {
      if (!byClass[st.class]) byClass[st.class] = [];
      byClass[st.class].push(st);
    });
    return allClasses.filter((c) => byClass[c]).map((cls) => {
      const list = byClass[cls];
      let marksSum = 0, maxSum = 0, passCount = 0, high = 0, low = 100;
      const bands = { a90: 0, b75: 0, c60: 0, d40: 0, e0: 0 };
      const testTotals = {};
      list.forEach((st) => {
        const { latest } = studentLatestPrev(st, allTests);
        if (!latest) return;
        const t = st.byTest[latest]; const p = pct(t.marks, t.max);
        marksSum += t.marks; maxSum += t.max;
        if (p >= settings.passMark) passCount++;
        high = Math.max(high, p); low = Math.min(low, p);
        if (p >= 90) bands.a90++; else if (p >= 75) bands.b75++; else if (p >= 60) bands.c60++; else if (p >= 40) bands.d40++; else bands.e0++;
        allTests.forEach((tn) => {
          const tt = st.byTest[tn];
          if (tt) { if (!testTotals[tn]) testTotals[tn] = { marks: 0, max: 0 }; testTotals[tn].marks += tt.marks; testTotals[tn].max += tt.max; }
        });
      });
      const avg = pct(marksSum, maxSum);
      const t1 = testTotals[allTests[0]] ? pct(testTotals[allTests[0]].marks, testTotals[allTests[0]].max) : null;
      const t2 = testTotals[allTests[allTests.length - 1]] ? pct(testTotals[allTests[allTests.length - 1]].marks, testTotals[allTests[allTests.length - 1]].max) : null;
      return {
        class: cls, count: list.length, avg, passPct: pct(passCount, list.length), high, low: low === 100 && !list.length ? 0 : low,
        bands, t1, t2, change: (t1 !== null && t2 !== null) ? t2 - t1 : null,
      };
    }).sort((a, b) => b.avg - a.avg);
  }, [students, allClasses, allTests, settings]);

  const sectionStats = useMemo(() => {
    const key = (st) => `${st.class}-${st.section}`;
    const byKey = {};
    students.forEach((st) => { const k = key(st); if (!byKey[k]) byKey[k] = []; byKey[k].push(st); });
    const classAvgMap = {}; classStats.forEach((c) => classAvgMap[c.class] = c.avg);
    return Object.entries(byKey).map(([k, list]) => {
      const [cls, sec] = k.split("-");
      let marksSum = 0, maxSum = 0, passCount = 0, high = 0, riskCount = 0;
      const testTotals = {};
      list.forEach((st) => {
        const { latest } = studentLatestPrev(st, allTests);
        if (!latest) return;
        const t = st.byTest[latest]; const p = pct(t.marks, t.max);
        marksSum += t.marks; maxSum += t.max;
        if (p >= settings.passMark) passCount++;
        if (p < settings.riskThreshold) riskCount++;
        high = Math.max(high, p);
        allTests.forEach((tn) => { const tt = st.byTest[tn]; if (tt) { if (!testTotals[tn]) testTotals[tn] = { marks: 0, max: 0 }; testTotals[tn].marks += tt.marks; testTotals[tn].max += tt.max; } });
      });
      const avg = pct(marksSum, maxSum);
      const t1 = testTotals[allTests[0]] ? pct(testTotals[allTests[0]].marks, testTotals[allTests[0]].max) : null;
      const t2 = testTotals[allTests[allTests.length - 1]] ? pct(testTotals[allTests[allTests.length - 1]].marks, testTotals[allTests[allTests.length - 1]].max) : null;
      return {
        class: cls, section: sec, label: `${cls}-${sec}`, count: list.length, avg, passPct: pct(passCount, list.length),
        high, riskCount, t1, t2, change: (t1 !== null && t2 !== null) ? t2 - t1 : null,
        vsClass: classAvgMap[cls] !== undefined ? avg - classAvgMap[cls] : null,
      };
    }).sort((a, b) => (a.class === b.class ? a.section.localeCompare(b.section) : allClasses.indexOf(a.class) - allClasses.indexOf(b.class)));
  }, [students, allTests, settings, classStats, allClasses]);

  const subjectStats = useMemo(() => {
    const bySubj = {};
    filteredRecords.forEach((r) => { if (!bySubj[r.subject]) bySubj[r.subject] = []; bySubj[r.subject].push(r); });
    return allSubjects.filter((s) => bySubj[s]).map((subj) => {
      const recs = bySubj[subj];
      const byTest = {};
      recs.forEach((r) => { if (!byTest[r.test]) byTest[r.test] = { marks: 0, max: 0, pcts: [] }; byTest[r.test].marks += r.marksObtained; byTest[r.test].max += r.maxMarks; byTest[r.test].pcts.push(pct(r.marksObtained, r.maxMarks)); });
      const latestTest = allTests.filter((t) => byTest[t]).slice(-1)[0];
      const firstTest = allTests.filter((t) => byTest[t])[0];
      const latestStats = byTest[latestTest];
      const avg = latestStats ? pct(latestStats.marks, latestStats.max) : null;
      const passCount = latestStats ? latestStats.pcts.filter((p) => p >= settings.passMark).length : 0;
      const weakCount = latestStats ? latestStats.pcts.filter((p) => p < settings.riskThreshold).length : 0;
      const high = latestStats ? Math.max(...latestStats.pcts) : null;
      const low = latestStats ? Math.min(...latestStats.pcts) : null;
      const mean = avg;
      const variance = latestStats ? latestStats.pcts.reduce((s, p) => s + Math.pow(p - mean, 2), 0) / latestStats.pcts.length : 0;
      const std = Math.sqrt(variance);
      const t1 = firstTest && byTest[firstTest] ? pct(byTest[firstTest].marks, byTest[firstTest].max) : null;
      const t2 = avg;
      return {
        subject: subj, avg, passPct: latestStats ? pct(passCount, latestStats.pcts.length) : null, high, low, std,
        weakCount, t1, t2, change: (t1 !== null && t2 !== null && firstTest !== latestTest) ? t2 - t1 : null,
      };
    }).sort((a, b) => (b.avg ?? 0) - (a.avg ?? 0));
  }, [filteredRecords, allSubjects, allTests, settings]);

  /* toppers / most improved / risk */
  const rankedStudents = useMemo(() => {
    return students.map((st) => {
      const { latest, prev } = studentLatestPrev(st, allTests);
      const latestPct = latest ? studentTestPct(st, latest) : null;
      const prevPct = prev ? studentTestPct(st, prev) : null;
      const improvement = (latestPct !== null && prevPct !== null) ? latestPct - prevPct : null;
      const subjPcts = latest ? Object.entries(st.byTest[latest].bySubject).map(([subj, v]) => ({ subj, pct: v.pct })) : [];
      const weakSubjects = subjPcts.filter((s) => s.pct < settings.passMark).map((s) => s.subj);
      const bestSubject = subjPcts.length ? subjPcts.reduce((a, b) => (a.pct > b.pct ? a : b)) : null;
      const worstSubject = subjPcts.length ? subjPcts.reduce((a, b) => (a.pct < b.pct ? a : b)) : null;
      let riskScore = 0;
      if (latestPct !== null && latestPct < settings.riskThreshold) riskScore += 2;
      if (improvement !== null && improvement <= -settings.declineThreshold) riskScore += 2;
      if (weakSubjects.length >= 2) riskScore += 1;
      const riskLevel = riskScore >= 3 ? "High" : riskScore >= 1 ? "Medium" : "Low";
      return { ...st, latest, prev, latestPct, prevPct, improvement, subjPcts, weakSubjects, bestSubject, worstSubject, riskScore, riskLevel };
    });
  }, [students, allTests, settings]);

  const toppers = useMemo(() => {
    const withLatest = rankedStudents.filter((s) => s.latestPct !== null);
    const schoolTopper = withLatest.length ? withLatest.reduce((a, b) => (a.latestPct > b.latestPct ? a : b)) : null;
    const classToppers = {};
    allClasses.forEach((c) => {
      const list = withLatest.filter((s) => s.class === c);
      if (list.length) classToppers[c] = list.reduce((a, b) => (a.latestPct > b.latestPct ? a : b));
    });
    const subjectToppers = {};
    allSubjects.forEach((subj) => {
      let best = null;
      withLatest.forEach((s) => {
        const sp = s.subjPcts.find((x) => x.subj === subj);
        if (sp && (!best || sp.pct > best.pct)) best = { name: s.studentName, class: s.class, section: s.section, pct: sp.pct };
      });
      if (best) subjectToppers[subj] = best;
    });
    const withImprovement = rankedStudents.filter((s) => s.improvement !== null);
    const mostImproved = [...withImprovement].sort((a, b) => b.improvement - a.improvement).slice(0, 8);
    const mostDeclined = [...withImprovement].sort((a, b) => a.improvement - b.improvement).slice(0, 8);
    return { schoolTopper, classToppers, subjectToppers, mostImproved, mostDeclined };
  }, [rankedStudents, allClasses, allSubjects]);

  const riskStudents = useMemo(() => rankedStudents.filter((s) => s.riskScore >= 1).sort((a, b) => b.riskScore - a.riskScore || (a.latestPct ?? 0) - (b.latestPct ?? 0)), [rankedStudents]);

  const interventionPriorities = useMemo(() => {
    const items = [];
    classStats.forEach((c) => {
      if (c.avg !== null && c.avg < settings.benchmark - 3) {
        items.push({ area: `Class ${c.class}`, issue: "Below school benchmark", evidence: `${fmtPct(c.avg)} avg (benchmark ${settings.benchmark}%)`, score: (settings.benchmark - c.avg) * 2, action: "Remedial support & benchmark review" });
      }
    });
    sectionStats.forEach((s) => {
      if (s.riskCount >= 3) {
        items.push({ area: `Class ${s.label}`, issue: "Multiple students at risk", evidence: `${s.riskCount} students below ${settings.riskThreshold}%`, score: s.riskCount * 3, action: "Individual student support plan" });
      }
      if (s.change !== null && s.change <= -5) {
        items.push({ area: `Class ${s.label}`, issue: "Declining performance", evidence: `${fmtPP(s.change)} vs prior test`, score: Math.abs(s.change) * 2.5, action: "Investigate section-level factors" });
      }
    });
    subjectStats.forEach((s) => {
      if (s.change !== null && s.change <= -5) {
        items.push({ area: s.subject, issue: "Subject decline", evidence: `${fmtPP(s.change)} change`, score: Math.abs(s.change) * 2.2, action: "Subject-level teaching intervention" });
      }
      if (s.avg !== null && s.avg < settings.benchmark - 8) {
        items.push({ area: s.subject, issue: "Low subject average", evidence: `${fmtPct(s.avg)} avg`, score: (settings.benchmark - s.avg) * 1.8, action: "Curriculum pace & support review" });
      }
    });
    items.sort((a, b) => b.score - a.score);
    return items.slice(0, 12).map((it, i) => ({
      ...it, priority: i + 1,
      level: it.score >= 40 ? "Immediate Attention" : it.score >= 22 ? "High Priority" : "Monitor",
    }));
  }, [classStats, sectionStats, subjectStats, settings]);

  /* ---------------- selected student ---------------- */
  const selectedStudent = useMemo(() => {
    if (!selectedStudentId) return null;
    const st = studentIndexFull.get(selectedStudentId);
    if (!st) return null;
    const { latest, prev } = studentLatestPrev(st, allTests);
    const latestPct = latest ? studentTestPct(st, latest) : null;
    const prevPct = prev ? studentTestPct(st, prev) : null;
    const seriesData = allTests.filter((t) => st.byTest[t]).map((t) => ({ test: t, value: round1(studentTestPct(st, t)) }));
    const subjectRows = allSubjects.map((subj) => {
      const t1 = prev ? st.byTest[prev]?.bySubject[subj] : null;
      const t2 = latest ? st.byTest[latest]?.bySubject[subj] : null;
      const change = (t1 && t2) ? t2.pct - t1.pct : null;
      let status = "—";
      if (change !== null) {
        if (change >= 5) status = "Improved"; else if (change >= -3) status = "Stable"; else if (change >= -10) status = "Needs Attention"; else status = "Significant Decline";
      }
      return { subject: subj, t1: t1 ? round1(t1.pct) : null, t2: t2 ? round1(t2.pct) : null, change, status };
    }).filter((r) => r.t1 !== null || r.t2 !== null);
    // class rank
    const classPeers = rankedStudents.filter((s) => s.class === st.class && s.section === st.section && s.latestPct !== null);
    const sorted = [...classPeers].sort((a, b) => b.latestPct - a.latestPct);
    const rank = sorted.findIndex((s) => s.studentId === st.studentId) + 1;
    const best = subjectRows.length ? subjectRows.reduce((a, b) => ((a.t2 ?? -1) > (b.t2 ?? -1) ? a : b)) : null;
    const worst = subjectRows.length ? subjectRows.reduce((a, b) => ((a.t2 ?? 101) < (b.t2 ?? 101) ? a : b)) : null;
    return { ...st, latest, prev, latestPct, prevPct, improvement: (latestPct !== null && prevPct !== null) ? latestPct - prevPct : null, seriesData, subjectRows, rank, rankOf: sorted.length, best, worst };
  }, [selectedStudentId, studentIndexFull, allTests, allSubjects, rankedStudents]);

  /* ---------------- search ---------------- */
  const searchResults = useMemo(() => {
    if (!search.trim()) return [];
    const q = search.trim().toLowerCase();
    const out = [];
    rankedStudents.forEach((s) => { if (s.studentName.toLowerCase().includes(q)) out.push({ type: "student", label: s.studentName, sub: `${s.class}-${s.section}`, id: s.studentId }); });
    allClasses.forEach((c) => { if (c.toLowerCase().includes(q)) out.push({ type: "class", label: `Class ${c}`, sub: "Class", id: c }); });
    allSubjects.forEach((s) => { if (s.toLowerCase().includes(q)) out.push({ type: "subject", label: s, sub: "Subject", id: s }); });
    return out.slice(0, 8);
  }, [search, rankedStudents, allClasses, allSubjects]);

  /* ---------------- export helpers ---------------- */
  const downloadCSV = (filename, rows) => {
    if (!rows.length) return;
    const headers = Object.keys(rows[0]);
    const csv = [headers.join(","), ...rows.map((r) => headers.map((h) => `"${String(r[h] ?? "").replace(/"/g, '""')}"`).join(","))].join("\n");
    const blob = new Blob([csv], { type: "text/csv" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a"); a.href = url; a.download = filename; a.click();
    URL.revokeObjectURL(url);
  };

  const exportStudentReport = () => downloadCSV("student_performance.csv", rankedStudents.map((s) => ({
    Student: s.studentName, Class: s.class, Section: s.section, Latest_Test: s.latest || "", Latest_Pct: s.latestPct !== null ? round1(s.latestPct) : "",
    Prev_Test: s.prev || "", Prev_Pct: s.prevPct !== null ? round1(s.prevPct) : "", Change_PP: s.improvement !== null ? round1(s.improvement) : "", Risk: s.riskLevel,
  })));

  /* ============================================================================
     RENDER
  ============================================================================ */
  if (stage === "upload") {
    return (
      <div style={{ fontFamily: FONT, background: C.bg, minHeight: 560, borderRadius: 16, overflow: "hidden" }}>
        <UploadScreen onData={handleUploadData} onUseDemo={useDemo} onSmartImport={handleSmartImport}
          error={uploadError} setError={setUploadError} aiImporting={aiImporting} aiProgress={aiProgress} />
      </div>
    );
  }

  if (stage === "mapping" && uploadCtx) {
    return (
      <div style={{ fontFamily: FONT, background: C.bg, minHeight: 560, borderRadius: 16, overflow: "hidden" }}>
        <MappingScreen
          headers={uploadCtx.headers} rows={uploadCtx.rows} mapping={uploadCtx.mapping}
          setMapping={(fn) => setUploadCtx((c) => ({ ...c, mapping: typeof fn === "function" ? fn(c.mapping) : fn }))}
          onBuild={buildFromMapping} onBack={resetToUpload}
        />
      </div>
    );
  }

  /* dashboard shell */
  const bandData = classStats.length ? [
    { band: "90-100%", count: classStats.reduce((s, c) => s + c.bands.a90, 0) },
    { band: "75-89%", count: classStats.reduce((s, c) => s + c.bands.b75, 0) },
    { band: "60-74%", count: classStats.reduce((s, c) => s + c.bands.c60, 0) },
    { band: "40-59%", count: classStats.reduce((s, c) => s + c.bands.d40, 0) },
    { band: "Below 40%", count: classStats.reduce((s, c) => s + c.bands.e0, 0) },
  ] : [];

  return (
    <div style={{ fontFamily: FONT, background: C.bg, borderRadius: 16, overflow: "hidden", display: "flex", height: 720, border: `1px solid ${C.border}` }}>
      {!presentation && (
        <Sidebar active={active} setActive={setActive} schoolName={settings.schoolName} isDemo={isDemo} onNewUpload={resetToUpload} />
      )}

      <div style={{ flex: 1, display: "flex", flexDirection: "column", minWidth: 0 }}>
        {/* TOP BAR */}
        <div style={{
          padding: "14px 22px", borderBottom: `1px solid ${C.border}`, background: C.card,
          display: "flex", alignItems: "center", gap: 14, justifyContent: "space-between", flexWrap: "wrap",
        }}>
          <div>
            <div style={{ fontSize: 15.5, fontWeight: 800, color: C.navy }}>{settings.schoolName}</div>
            <div style={{ fontSize: 11.5, color: C.subtext }}>Academic Session {settings.session} {isDemo && <span style={{ color: C.amber, fontWeight: 700 }}>· DEMO DATA — Upload Excel to view actual school performance</span>}</div>
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            <div style={{ position: "relative" }}>
              <Search size={14} style={{ position: "absolute", left: 10, top: 9, color: C.faint }} />
              <input
                value={search} onChange={(e) => setSearch(e.target.value)}
                placeholder="Search student, class or subject"
                style={{ border: `1px solid ${C.border}`, borderRadius: 9, padding: "7px 10px 7px 30px", fontSize: 12.5, width: 220, outline: "none" }}
              />
              {searchResults.length > 0 && (
                <div style={{ position: "absolute", top: 34, left: 0, width: 240, background: "#fff", border: `1px solid ${C.border}`, borderRadius: 10, boxShadow: "0 10px 24px rgba(11,42,74,0.14)", zIndex: 20, overflow: "hidden" }}>
                  {searchResults.map((r, i) => (
                    <div key={i} onClick={() => {
                      if (r.type === "student") { setSelectedStudentId(r.id); setActive("student"); }
                      if (r.type === "class") { setFilters((f) => ({ ...f, class: r.id })); setActive("class"); }
                      if (r.type === "subject") { setFilters((f) => ({ ...f, subject: r.id })); setActive("subject"); }
                      setSearch("");
                    }} style={{ padding: "8px 12px", cursor: "pointer", fontSize: 12.5, borderBottom: i < searchResults.length - 1 ? `1px solid ${C.border}` : "none" }}
                      onMouseEnter={(e) => e.currentTarget.style.background = C.blueLight}
                      onMouseLeave={(e) => e.currentTarget.style.background = "transparent"}
                    >
                      <span style={{ fontWeight: 700, color: C.text }}>{r.label}</span>
                      <span style={{ color: C.faint }}> · {r.sub}</span>
                    </div>
                  ))}
                </div>
              )}
            </div>
            <button onClick={() => setPresentation((p) => !p)} style={{
              display: "flex", alignItems: "center", gap: 6, background: presentation ? C.navy : "#fff",
              color: presentation ? "#fff" : C.navy, border: `1px solid ${presentation ? C.navy : C.border}`, borderRadius: 9,
              padding: "7px 12px", fontSize: 12.5, fontWeight: 700, cursor: "pointer",
            }}>
              <Maximize2 size={13} /> {presentation ? "Exit Presentation" : "Presentation Mode"}
            </button>
          </div>
        </div>

        {/* BREADCRUMB */}
        <div style={{ padding: "10px 22px 0", fontSize: 12, color: C.subtext, display: "flex", alignItems: "center", gap: 6 }}>
          <span style={{ color: C.navy, fontWeight: 700 }}>Dashboard</span>
          {filters.class && <><ChevronRight size={12} /><span>{filters.class}</span></>}
          {filters.section && <><ChevronRight size={12} /><span>{filters.section}</span></>}
          {filters.subject && <><ChevronRight size={12} /><span>{filters.subject}</span></>}
          {active === "student" && selectedStudent && <><ChevronRight size={12} /><span style={{ color: C.text, fontWeight: 700 }}>{selectedStudent.studentName}</span></>}
        </div>

        {/* CONTENT */}
        <div style={{ flex: 1, overflowY: "auto", padding: "16px 22px 32px" }}>
          {!presentation && active !== "settings" && active !== "reports" && (
            <div style={{ marginBottom: 16 }}>
              <FilterBar filters={filters} setFilters={setFilters} options={filterOptions} onReset={resetFilters} />
            </div>
          )}

          {active === "overview" && (
            <OverviewPage summary={summary} settings={settings} classStats={classStats} bandData={bandData}
              toppers={toppers} presentation={presentation} allTests={allTests}
              onGoClass={(c) => { setFilters((f) => ({ ...f, class: c })); setActive("class"); }}
              subjectStats={subjectStats} riskCount={riskStudents.length}
              onGoIntervention={() => setActive("intervention")} />
          )}

          {active === "class" && (
            <ClassPage classStats={classStats} settings={settings}
              onSelectClass={(c) => setFilters((f) => ({ ...f, class: f.class === c ? null : c }))}
              selectedClass={filters.class} />
          )}

          {active === "section" && (
            <SectionPage sectionStats={sectionStats}
              onSelectSection={(c, s) => setFilters((f) => ({ ...f, class: c, section: s }))} />
          )}

          {active === "subject" && (
            <SubjectPage subjectStats={subjectStats} settings={settings}
              onSelectSubject={(s) => setFilters((f) => ({ ...f, subject: f.subject === s ? null : s }))} selectedSubject={filters.subject} />
          )}

          {active === "student" && (
            <StudentPage students={rankedStudents} selectedStudent={selectedStudent}
              onSelect={setSelectedStudentId} settings={settings} />
          )}

          {active === "progress" && (
            <ProgressPage summary={summary} settings={settings} classStats={classStats} sectionStats={sectionStats} subjectStats={subjectStats} allTests={allTests} />
          )}

          {active === "intervention" && (
            <InterventionPage riskStudents={riskStudents} priorities={interventionPriorities} settings={settings}
              onSelectStudent={(id) => { setSelectedStudentId(id); setActive("student"); }} onExport={exportStudentReport} />
          )}

          {active === "toppers" && (
            <ToppersPage toppers={toppers} onSelectStudent={(id) => { setSelectedStudentId(id); setActive("student"); }} />
          )}

          {active === "reports" && (
            <ReportsPage reportSections={reportSections} setReportSections={setReportSections}
              summary={summary} classStats={classStats} sectionStats={sectionStats} subjectStats={subjectStats}
              toppers={toppers} riskStudents={riskStudents} settings={settings}
              onExportCSV={exportStudentReport}
              onExportClassCSV={() => downloadCSV("class_performance.csv", classStats.map((c) => ({ Class: c.class, Students: c.count, Average: round1(c.avg), Pass_Pct: round1(c.passPct), Highest: round1(c.high), Change_PP: c.change !== null ? round1(c.change) : "" })))}
            />
          )}

          {active === "settings" && (
            <SettingsPage settings={settings} setSettings={setSettings} isDemo={isDemo} onNewUpload={resetToUpload} recordCount={records.length} studentCount={studentIndexFull.size} />
          )}
        </div>
      </div>
    </div>
  );
}

/* ============================================================================
   PAGE: OVERVIEW
============================================================================ */
function OverviewPage({ summary, settings, classStats, bandData, toppers, presentation, allTests, onGoClass, subjectStats, riskCount, onGoIntervention }) {
  const best3 = [...classStats].sort((a, b) => b.avg - a.avg).slice(0, 3);
  const worst3 = [...classStats].sort((a, b) => a.avg - b.avg).slice(0, 3);
  const bestSubject = subjectStats[0];
  const worstSubject = [...subjectStats].sort((a, b) => (a.avg ?? 0) - (b.avg ?? 0))[0];

  return (
    <div>
      <SectionTitle eyebrow="School Performance Overview" title="Executive Summary" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(160px,1fr))", gap: 12, marginBottom: 20 }}>
        <KpiCard icon={<TrendingUp />} label="School Average" value={fmtPct(summary.overallPct)} tone="navy" sub={summary.improvement !== null ? `${fmtPP(summary.improvement)} vs prior test` : "Latest test"} />
        <KpiCard icon={<CheckCircle2 />} label="Pass Percentage" value={fmtPct(summary.passPct)} tone="green" sub={`${settings.passMark}% pass mark`} />
        <KpiCard icon={<Star />} label="Distinction %" value={fmtPct(summary.distinctionPct)} tone="teal" sub={`≥ ${settings.distinctionThreshold}% threshold`} />
        <KpiCard icon={<Trophy />} label="Top Performer" value={summary.topStudent ? fmtPct(summary.topStudent.pct) : "—"} tone="amber" sub={summary.topStudent ? `${summary.topStudent.name} · ${summary.topStudent.class}-${summary.topStudent.section}` : "No data"} />
        <KpiCard icon={<AlertTriangle />} label="Needs Attention" value={riskCount} tone="red" sub="Students flagged for intervention" />
        <KpiCard icon={<Users />} label="Students" value={summary.studentCount} tone="navy" sub="In current selection" />
      </div>

      <div style={{ display: "grid", gridTemplateColumns: presentation ? "1fr" : "1.4fr 1fr", gap: 16, marginBottom: 16 }}>
        <Card style={{ padding: 18 }}>
          <SectionTitle eyebrow="Trend" title="Performance Trend Across Examinations" />
          <ProgressionChart data={summary.testSeries} benchmark={settings.benchmark} />
        </Card>
        <Card style={{ padding: 18 }}>
          <SectionTitle eyebrow="Distribution" title="Performance Bands" />
          {bandData.length === 0 || bandData.every(b => b.count === 0) ? <EmptyState icon={<Layers size={22} />} text="No data." /> : (
            <ResponsiveContainer width="100%" height={230}>
              <BarChart data={bandData} margin={{ top: 4, right: 8, left: -16, bottom: 0 }}>
                <CartesianGrid stroke={C.border} vertical={false} />
                <XAxis dataKey="band" tick={{ fontSize: 10.5, fill: C.subtext }} axisLine={{ stroke: C.border }} tickLine={false} />
                <YAxis tick={{ fontSize: 11, fill: C.subtext }} axisLine={false} tickLine={false} />
                <Tooltip contentStyle={CHART_TOOLTIP_STYLE} />
                <Bar dataKey="count" radius={[6, 6, 0, 0]} fill={C.teal} />
              </BarChart>
            </ResponsiveContainer>
          )}
        </Card>
      </div>

      {!presentation && (
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 16 }}>
          <Card style={{ padding: 18 }}>
            <SectionTitle title="Best Performing Classes" right={<Pill tone="good">Top 3</Pill>} />
            {best3.map((c) => (
              <div key={c.class} onClick={() => onGoClass(c.class)} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "9px 4px", borderBottom: `1px solid ${C.border}`, cursor: "pointer" }}>
                <span style={{ fontSize: 13, fontWeight: 700, color: C.text }}>Class {c.class}</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: C.green, fontFamily: NUMFONT }}>{fmtPct(c.avg)}</span>
              </div>
            ))}
          </Card>
          <Card style={{ padding: 18 }}>
            <SectionTitle title="Classes Requiring Attention" right={<Pill tone="warn">Watch</Pill>} />
            {worst3.map((c) => (
              <div key={c.class} onClick={() => onGoClass(c.class)} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "9px 4px", borderBottom: `1px solid ${C.border}`, cursor: "pointer" }}>
                <span style={{ fontSize: 13, fontWeight: 700, color: C.text }}>Class {c.class}</span>
                <span style={{ fontSize: 13, fontWeight: 800, color: C.red, fontFamily: NUMFONT }}>{fmtPct(c.avg)}</span>
              </div>
            ))}
          </Card>
        </div>
      )}

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
        <Card style={{ padding: 18 }}>
          <div style={{ fontSize: 12, fontWeight: 700, color: C.subtext, marginBottom: 8 }}>Best Subject</div>
          {bestSubject ? <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ fontWeight: 700 }}>{bestSubject.subject}</span><span style={{ color: C.green, fontWeight: 800, fontFamily: NUMFONT }}>{fmtPct(bestSubject.avg)}</span></div> : <EmptyState icon={<BookOpen size={18}/>} text="No data" />}
        </Card>
        <Card style={{ padding: 18 }}>
          <div style={{ fontSize: 12, fontWeight: 700, color: C.subtext, marginBottom: 8 }}>Weakest Subject</div>
          {worstSubject ? <div style={{ display: "flex", justifyContent: "space-between" }}><span style={{ fontWeight: 700 }}>{worstSubject.subject}</span><span style={{ color: C.red, fontWeight: 800, fontFamily: NUMFONT }}>{fmtPct(worstSubject.avg)}</span></div> : <EmptyState icon={<BookOpen size={18}/>} text="No data" />}
        </Card>
      </div>

      {!presentation && (
        <div style={{ marginTop: 16 }} onClick={onGoIntervention}>
          <Card hoverable onClick={onGoIntervention} style={{ padding: 16, display: "flex", alignItems: "center", justifyContent: "space-between", background: riskCount > 0 ? C.redSoft : C.greenSoft, border: "none" }}>
            <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
              <AlertTriangle size={18} color={riskCount > 0 ? C.red : C.green} />
              <span style={{ fontSize: 13.5, fontWeight: 700, color: riskCount > 0 ? C.red : C.green }}>{riskCount > 0 ? `${riskCount} students flagged for intervention` : "No students currently flagged for intervention"}</span>
            </div>
            <ChevronRight size={16} color={riskCount > 0 ? C.red : C.green} />
          </Card>
        </div>
      )}
    </div>
  );
}

/* ============================================================================
   PAGE: CLASS
============================================================================ */
function ClassPage({ classStats, settings, onSelectClass, selectedClass }) {
  const chartData = classStats.map((c) => ({ label: c.class, value: round1(c.avg) }));
  return (
    <div>
      <SectionTitle eyebrow="Class Analytics" title="Class Performance" right={<Pill tone="info">Click a class to drill down</Pill>} />
      <Card style={{ padding: 18, marginBottom: 16 }}>
        <ClassBarChart data={chartData} onBarClick={(d) => onSelectClass(d.label)} />
      </Card>
      <Card style={{ padding: 0, overflow: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead><tr>
            <Th>Class</Th><Th align="right">Students</Th><Th align="right">Average</Th><Th align="right">Pass %</Th>
            <Th align="right">Highest</Th><Th align="right">Lowest</Th><Th align="right">Change</Th><Th>Status</Th>
          </tr></thead>
          <tbody>
            {classStats.map((c) => {
              const status = c.avg >= settings.benchmark ? "good" : c.avg >= settings.benchmark - 10 ? "monitor" : "critical";
              return (
                <tr key={c.class} onClick={() => onSelectClass(c.class)} style={{ cursor: "pointer", background: selectedClass === c.class ? C.blueLight : "transparent" }}>
                  <Td bold>Class {c.class}</Td>
                  <Td align="right">{c.count}</Td>
                  <Td align="right" bold>{fmtPct(c.avg)}</Td>
                  <Td align="right">{fmtPct(c.passPct)}</Td>
                  <Td align="right">{fmtPct(c.high)}</Td>
                  <Td align="right">{fmtPct(c.low)}</Td>
                  <Td align="right"><span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}><TrendArrow value={c.change} /> {fmtPP(c.change)}</span></Td>
                  <Td><span style={{ display: "flex", alignItems: "center", gap: 6 }}><StatusDot level={status} /> {status === "good" ? "Performing Well" : status === "monitor" ? "Monitor" : "Needs Attention"}</span></Td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </Card>

      {classStats.length > 0 && (
        <div style={{ marginTop: 16 }}>
          <SectionTitle title="Class Score Distribution" />
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(220px,1fr))", gap: 12 }}>
            {classStats.filter((c) => !selectedClass || c.class === selectedClass).map((c) => (
              <Card key={c.class} style={{ padding: 14 }}>
                <div style={{ fontWeight: 800, color: C.navy, marginBottom: 8, fontSize: 13 }}>Class {c.class}</div>
                {[["90-100%", c.bands.a90, C.green], ["75-89%", c.bands.b75, C.teal], ["60-74%", c.bands.c60, C.navySoft], ["40-59%", c.bands.d40, C.amber], ["Below 40%", c.bands.e0, C.red]].map(([label, count, color]) => (
                  <div key={label} style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 5 }}>
                    <span style={{ fontSize: 11, width: 66, color: C.subtext }}>{label}</span>
                    <div style={{ flex: 1, background: "#EEF1F5", borderRadius: 4, height: 7 }}>
                      <div style={{ width: `${c.count ? (count / c.count) * 100 : 0}%`, background: color, height: 7, borderRadius: 4 }} />
                    </div>
                    <span style={{ fontSize: 11, fontWeight: 700, width: 18, textAlign: "right" }}>{count}</span>
                  </div>
                ))}
              </Card>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

/* ============================================================================
   PAGE: SECTION (Performance Matrix)
============================================================================ */
function SectionPage({ sectionStats, onSelectSection }) {
  const statusOf = (s) => {
    if (s.riskCount >= 4 || (s.change !== null && s.change <= -8)) return "critical";
    if (s.riskCount >= 2 || (s.change !== null && s.change < 0)) return "warn";
    if (s.vsClass !== null && s.vsClass < -3) return "monitor";
    return "good";
  };
  const statusLabel = { good: "Performing Well", monitor: "Monitor", warn: "Improvement Required", critical: "Immediate Intervention" };
  const statusEmoji = { good: "🟢", monitor: "🟡", warn: "🟠", critical: "🔴" };

  return (
    <div>
      <SectionTitle eyebrow="Management View" title="Section Performance Matrix" right={<Pill tone="info">Click a row to drill down</Pill>} />
      <Card style={{ padding: 0, overflow: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead><tr>
            <Th>Class-Section</Th><Th align="right">Students</Th><Th align="right">Average</Th><Th align="right">Pass %</Th>
            <Th align="right">Test 1</Th><Th align="right">Test 2</Th><Th align="right">Change</Th><Th align="right">At Risk</Th><Th>Status</Th>
          </tr></thead>
          <tbody>
            {sectionStats.map((s) => {
              const status = statusOf(s);
              return (
                <tr key={s.label} onClick={() => onSelectSection(s.class, s.section)} style={{ cursor: "pointer" }}
                  onMouseEnter={(e) => e.currentTarget.style.background = C.blueLight}
                  onMouseLeave={(e) => e.currentTarget.style.background = "transparent"}>
                  <Td bold>{s.label}</Td>
                  <Td align="right">{s.count}</Td>
                  <Td align="right" bold>{fmtPct(s.avg)}</Td>
                  <Td align="right">{fmtPct(s.passPct)}</Td>
                  <Td align="right">{fmtPct(s.t1)}</Td>
                  <Td align="right">{fmtPct(s.t2)}</Td>
                  <Td align="right"><span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}><TrendArrow value={s.change} />{fmtPP(s.change)}</span></Td>
                  <Td align="right">{s.riskCount > 0 ? <Pill tone="bad">{s.riskCount}</Pill> : <Pill tone="good">0</Pill>}</Td>
                  <Td><span>{statusEmoji[status]} {statusLabel[status]}</span></Td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </Card>

      <div style={{ marginTop: 18 }}>
        <SectionTitle title="Section vs Class Benchmark" />
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px,1fr))", gap: 12 }}>
          {sectionStats.map((s) => (
            <Card key={s.label} style={{ padding: 14 }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
                <span style={{ fontWeight: 800, color: C.navy, fontSize: 13 }}>{s.label}</span>
                <TrendArrow value={s.vsClass} />
              </div>
              <div style={{ fontSize: 20, fontWeight: 800, fontFamily: NUMFONT, color: C.text }}>{fmtPct(s.avg)}</div>
              <div style={{ fontSize: 11.5, color: C.subtext, marginTop: 3 }}>{s.vsClass !== null ? `${fmtPP(s.vsClass)} vs Class ${s.class} average` : "—"}</div>
            </Card>
          ))}
        </div>
      </div>
    </div>
  );
}

/* ============================================================================
   PAGE: SUBJECT
============================================================================ */
function SubjectPage({ subjectStats, settings, onSelectSubject, selectedSubject }) {
  const chartData = subjectStats.map((s) => ({ label: s.subject, value: round1(s.avg) }));
  const declining = subjectStats.filter((s) => s.change !== null && s.change < 0).sort((a, b) => a.change - b.change);
  return (
    <div>
      <SectionTitle eyebrow="Subject Analytics" title="Subject Performance" right={<Pill tone="info">Click a subject to filter</Pill>} />
      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 16 }}>
        <Card style={{ padding: 18 }}>
          <SectionTitle title="Subject Ranking" />
          <SubjectRankChart data={chartData} />
        </Card>
        <Card style={{ padding: 18 }}>
          <SectionTitle title="Subjects Requiring Attention" />
          {declining.length === 0 ? <EmptyState icon={<CheckCircle2 size={20} />} text="No subjects show a decline between tests." /> : (
            declining.map((s) => (
              <div key={s.subject} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", padding: "9px 4px", borderBottom: `1px solid ${C.border}` }}>
                <span style={{ fontWeight: 700, fontSize: 13 }}>{s.subject}</span>
                <span style={{ color: C.red, fontWeight: 800, fontFamily: NUMFONT, fontSize: 13 }}>{fmtPP(s.change)}</span>
              </div>
            ))
          )}
        </Card>
      </div>

      <Card style={{ padding: 0, overflow: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead><tr>
            <Th>Subject</Th><Th align="right">Average</Th><Th align="right">Pass %</Th><Th align="right">Highest</Th>
            <Th align="right">Lowest</Th><Th align="right">Std Dev</Th><Th align="right">Change</Th><Th align="right">Weak Students</Th>
          </tr></thead>
          <tbody>
            {subjectStats.map((s) => (
              <tr key={s.subject} onClick={() => onSelectSubject(s.subject)} style={{ cursor: "pointer", background: selectedSubject === s.subject ? C.blueLight : "transparent" }}>
                <Td bold>{s.subject}</Td>
                <Td align="right" bold>{fmtPct(s.avg)}</Td>
                <Td align="right">{fmtPct(s.passPct)}</Td>
                <Td align="right">{fmtPct(s.high)}</Td>
                <Td align="right">{fmtPct(s.low)}</Td>
                <Td align="right">{round1(s.std) ?? "—"}</Td>
                <Td align="right"><span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}><TrendArrow value={s.change} />{fmtPP(s.change)}</span></Td>
                <Td align="right">{s.weakCount > 0 ? <Pill tone="bad">{s.weakCount}</Pill> : <Pill tone="good">0</Pill>}</Td>
              </tr>
            ))}
          </tbody>
        </table>
      </Card>
    </div>
  );
}

/* ============================================================================
   PAGE: STUDENT
============================================================================ */
function StudentPage({ students, selectedStudent, onSelect, settings }) {
  const [q, setQ] = useState("");
  const list = useMemo(() => {
    const filtered = q ? students.filter((s) => s.studentName.toLowerCase().includes(q.toLowerCase())) : students;
    return [...filtered].sort((a, b) => (b.latestPct ?? -1) - (a.latestPct ?? -1)).slice(0, 60);
  }, [students, q]);

  if (!selectedStudent) {
    return (
      <div>
        <SectionTitle eyebrow="Student Performance" title="Select a student to view their profile" />
        <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Filter by name..." style={{ border: `1px solid ${C.border}`, borderRadius: 9, padding: "9px 12px", fontSize: 13, width: 260, marginBottom: 14 }} />
        <Card style={{ padding: 0, overflow: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse" }}>
            <thead><tr><Th>Student</Th><Th>Class</Th><Th align="right">Latest %</Th><Th align="right">Change</Th></tr></thead>
            <tbody>
              {list.length === 0 ? (
                <tr><td colSpan={4}><EmptyState icon={<UserSquare2 size={20} />} text="No students found." /></td></tr>
              ) : list.map((s) => (
                <tr key={s.studentId} onClick={() => onSelect(s.studentId)} style={{ cursor: "pointer" }}
                  onMouseEnter={(e) => e.currentTarget.style.background = C.blueLight}
                  onMouseLeave={(e) => e.currentTarget.style.background = "transparent"}>
                  <Td bold>{s.studentName}</Td>
                  <Td>{s.class}-{s.section}</Td>
                  <Td align="right">{fmtPct(s.latestPct)}</Td>
                  <Td align="right"><span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}><TrendArrow value={s.improvement} />{fmtPP(s.improvement)}</span></Td>
                </tr>
              ))}
            </tbody>
          </table>
        </Card>
      </div>
    );
  }

  const st = selectedStudent;
  return (
    <div>
      <div onClick={() => onSelect(null)} style={{ display: "flex", alignItems: "center", gap: 6, color: C.subtext, fontSize: 12.5, marginBottom: 12, cursor: "pointer" }}>
        <ArrowLeft size={14} /> Back to student list
      </div>
      <Card style={{ padding: 20, marginBottom: 16, display: "flex", justifyContent: "space-between", flexWrap: "wrap", gap: 16 }}>
        <div style={{ display: "flex", gap: 14, alignItems: "center" }}>
          <div style={{ width: 52, height: 52, borderRadius: 14, background: `linear-gradient(140deg, ${C.navy}, ${C.teal})`, display: "flex", alignItems: "center", justifyContent: "center", color: "#fff", fontWeight: 800, fontSize: 18 }}>
            {st.studentName.split(" ").map((w) => w[0]).slice(0, 2).join("")}
          </div>
          <div>
            <div style={{ fontSize: 18, fontWeight: 800, color: C.navy }}>{st.studentName}</div>
            <div style={{ fontSize: 12.5, color: C.subtext }}>Class {st.class}-{st.section} · Roll {st.studentId}</div>
          </div>
        </div>
        <div style={{ display: "flex", gap: 22 }}>
          <div>
            <div style={{ fontSize: 11, color: C.subtext, fontWeight: 700, textTransform: "uppercase" }}>Overall %</div>
            <div style={{ fontSize: 22, fontWeight: 800, fontFamily: NUMFONT }}>{fmtPct(st.latestPct)}</div>
          </div>
          <div>
            <div style={{ fontSize: 11, color: C.subtext, fontWeight: 700, textTransform: "uppercase" }}>Class Rank</div>
            <div style={{ fontSize: 22, fontWeight: 800, fontFamily: NUMFONT }}>{st.rank || "—"}<span style={{ fontSize: 13, color: C.faint }}>/{st.rankOf}</span></div>
          </div>
          <div>
            <div style={{ fontSize: 11, color: C.subtext, fontWeight: 700, textTransform: "uppercase" }}>Improvement</div>
            <div style={{ fontSize: 22, fontWeight: 800, fontFamily: NUMFONT, color: st.improvement > 0 ? C.green : st.improvement < 0 ? C.red : C.text }}>{fmtPP(st.improvement)}</div>
          </div>
        </div>
      </Card>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16, marginBottom: 16 }}>
        <KpiCard icon={<Star />} label="Highest Subject" value={st.best ? st.best.subject : "—"} tone="green" sub={st.best ? fmtPct(st.best.t2) : ""} />
        <KpiCard icon={<AlertTriangle />} label="Lowest Subject" value={st.worst ? st.worst.subject : "—"} tone="red" sub={st.worst ? fmtPct(st.worst.t2) : ""} />
      </div>

      <Card style={{ padding: 18, marginBottom: 16 }}>
        <SectionTitle title="Student Progress" />
        <ProgressionChart data={st.seriesData} benchmark={settings.benchmark} />
      </Card>

      <Card style={{ padding: 0, overflow: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead><tr><Th>Subject</Th><Th align="right">Test 1</Th><Th align="right">Test 2</Th><Th align="right">Change</Th><Th>Status</Th></tr></thead>
          <tbody>
            {st.subjectRows.map((r) => {
              const tone = r.status === "Improved" ? "good" : r.status === "Stable" ? "info" : r.status === "Needs Attention" ? "warn" : r.status === "Significant Decline" ? "bad" : "neutral";
              return (
                <tr key={r.subject}>
                  <Td bold>{r.subject}</Td>
                  <Td align="right">{r.t1 !== null ? `${r.t1}%` : "—"}</Td>
                  <Td align="right">{r.t2 !== null ? `${r.t2}%` : "—"}</Td>
                  <Td align="right">{r.change !== null ? fmtPP(r.change) : "—"}</Td>
                  <Td><Pill tone={tone}>{r.status}</Pill></Td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </Card>
    </div>
  );
}

/* ============================================================================
   PAGE: PROGRESS (Test 1 vs Test 2)
============================================================================ */
function ProgressPage({ summary, settings, classStats, sectionStats, subjectStats, allTests }) {
  const t1 = allTests[0], t2 = allTests[allTests.length - 1];
  return (
    <div>
      <SectionTitle eyebrow="Performance Progression" title={`${t1 || "Test 1"} → ${t2 || "Test 2"}`} />
      <Card style={{ padding: 18, marginBottom: 16 }}>
        <div style={{ display: "flex", gap: 32, alignItems: "center", flexWrap: "wrap", marginBottom: 6 }}>
          {summary.testSeries.map((t, i) => (
            <div key={t.test} style={{ display: "flex", alignItems: "center", gap: 10 }}>
              <div>
                <div style={{ fontSize: 11, color: C.subtext, fontWeight: 700 }}>{t.test}</div>
                <div style={{ fontSize: 22, fontWeight: 800, fontFamily: NUMFONT }}>{t.value}%</div>
              </div>
              {i < summary.testSeries.length - 1 && <ChevronRight size={18} color={C.faint} />}
            </div>
          ))}
          {summary.improvement !== null && (
            <Pill tone={summary.improvement > 0 ? "good" : summary.improvement < 0 ? "bad" : "neutral"}>{fmtPP(summary.improvement)} school-wide</Pill>
          )}
        </div>
        <ProgressionChart data={summary.testSeries} benchmark={settings.benchmark} />
      </Card>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
        <Card style={{ padding: 18 }}>
          <SectionTitle title="By Class" />
          <div style={{ maxHeight: 260, overflowY: "auto" }}>
            {classStats.map((c) => (
              <div key={c.class} style={{ display: "flex", justifyContent: "space-between", padding: "8px 4px", borderBottom: `1px solid ${C.border}`, fontSize: 13 }}>
                <span style={{ fontWeight: 700 }}>Class {c.class}</span>
                <span>{fmtPct(c.t1)} → {fmtPct(c.t2)}</span>
                <span style={{ display: "inline-flex", alignItems: "center", gap: 4, fontWeight: 700, color: c.change > 0 ? C.green : c.change < 0 ? C.red : C.subtext }}><TrendArrow value={c.change} />{fmtPP(c.change)}</span>
              </div>
            ))}
          </div>
        </Card>
        <Card style={{ padding: 18 }}>
          <SectionTitle title="By Subject" />
          <div style={{ maxHeight: 260, overflowY: "auto" }}>
            {subjectStats.map((s) => (
              <div key={s.subject} style={{ display: "flex", justifyContent: "space-between", padding: "8px 4px", borderBottom: `1px solid ${C.border}`, fontSize: 13 }}>
                <span style={{ fontWeight: 700 }}>{s.subject}</span>
                <span>{s.t1 !== null ? fmtPct(s.t1) : "—"} → {fmtPct(s.t2)}</span>
                <span style={{ display: "inline-flex", alignItems: "center", gap: 4, fontWeight: 700, color: s.change > 0 ? C.green : s.change < 0 ? C.red : C.subtext }}><TrendArrow value={s.change} />{s.change !== null ? fmtPP(s.change) : "—"}</span>
              </div>
            ))}
          </div>
        </Card>
      </div>

      <div style={{ marginTop: 16 }}>
        <SectionTitle title="By Section" />
        <Card style={{ padding: 0, overflow: "auto" }}>
          <table style={{ width: "100%", borderCollapse: "collapse" }}>
            <thead><tr><Th>Section</Th><Th align="right">Test 1</Th><Th align="right">Test 2</Th><Th align="right">Change</Th></tr></thead>
            <tbody>
              {sectionStats.map((s) => (
                <tr key={s.label}>
                  <Td bold>{s.label}</Td>
                  <Td align="right">{fmtPct(s.t1)}</Td>
                  <Td align="right">{fmtPct(s.t2)}</Td>
                  <Td align="right"><span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}><TrendArrow value={s.change} />{fmtPP(s.change)}</span></Td>
                </tr>
              ))}
            </tbody>
          </table>
        </Card>
      </div>
    </div>
  );
}

/* ============================================================================
   PAGE: INTERVENTION
============================================================================ */
function InterventionPage({ riskStudents, priorities, settings, onSelectStudent, onExport }) {
  const levelTone = { "Immediate Attention": "bad", "High Priority": "warn", "Monitor": "info" };
  return (
    <div>
      <SectionTitle eyebrow="Management Priority" title="Academic Intervention Priority" right={
        <button onClick={onExport} style={{ display: "flex", alignItems: "center", gap: 6, background: C.navy, color: "#fff", border: "none", borderRadius: 8, padding: "8px 12px", fontSize: 12, fontWeight: 700, cursor: "pointer" }}><Download size={13} /> Export list</button>
      } />
      <Card style={{ padding: 0, overflow: "auto", marginBottom: 22 }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead><tr><Th align="right">Priority</Th><Th>Area</Th><Th>Issue</Th><Th>Evidence</Th><Th>Recommended Action</Th><Th>Level</Th></tr></thead>
          <tbody>
            {priorities.length === 0 ? (
              <tr><td colSpan={6}><EmptyState icon={<Target size={20} />} text="No priority intervention areas identified from current data." /></td></tr>
            ) : priorities.map((p) => (
              <tr key={p.priority + p.area + p.issue}>
                <Td align="right" bold>{p.priority}</Td>
                <Td bold>{p.area}</Td>
                <Td>{p.issue}</Td>
                <Td>{p.evidence}</Td>
                <Td>{p.action}</Td>
                <Td><Pill tone={levelTone[p.level]}>{p.level}</Pill></Td>
              </tr>
            ))}
          </tbody>
        </table>
      </Card>

      <SectionTitle eyebrow="Student-Level Risk" title="Student Intervention List" right={<Pill tone="bad">{riskStudents.length} flagged</Pill>} />
      <Card style={{ padding: 0, overflow: "auto" }}>
        <table style={{ width: "100%", borderCollapse: "collapse" }}>
          <thead><tr>
            <Th>Student</Th><Th>Class</Th><Th align="right">Average</Th><Th align="right">Test 1</Th><Th align="right">Test 2</Th>
            <Th align="right">Change</Th><Th>Weak Subjects</Th><Th>Risk</Th>
          </tr></thead>
          <tbody>
            {riskStudents.length === 0 ? (
              <tr><td colSpan={8}><EmptyState icon={<CheckCircle2 size={20} />} text="No students currently meet the risk criteria." /></td></tr>
            ) : riskStudents.map((s) => (
              <tr key={s.studentId} onClick={() => onSelectStudent(s.studentId)} style={{ cursor: "pointer" }}
                onMouseEnter={(e) => e.currentTarget.style.background = C.blueLight}
                onMouseLeave={(e) => e.currentTarget.style.background = "transparent"}>
                <Td bold>{s.studentName}</Td>
                <Td>{s.class}-{s.section}</Td>
                <Td align="right">{fmtPct(s.latestPct)}</Td>
                <Td align="right">{fmtPct(s.prevPct)}</Td>
                <Td align="right">{fmtPct(s.latestPct)}</Td>
                <Td align="right"><span style={{ display: "inline-flex", alignItems: "center", gap: 4 }}><TrendArrow value={s.improvement} />{fmtPP(s.improvement)}</span></Td>
                <Td>{s.weakSubjects.length ? s.weakSubjects.join(", ") : "—"}</Td>
                <Td><Pill tone={s.riskLevel === "High" ? "bad" : s.riskLevel === "Medium" ? "warn" : "good"}>{s.riskLevel === "High" ? "🔴 High" : s.riskLevel === "Medium" ? "🟠 Medium" : "🟢 Low"}</Pill></Td>
              </tr>
            ))}
          </tbody>
        </table>
      </Card>
      <div style={{ fontSize: 11.5, color: C.faint, marginTop: 10 }}>Risk threshold: below {settings.riskThreshold}% · Decline threshold: {settings.declineThreshold} percentage points · adjustable in Settings.</div>
    </div>
  );
}

/* ============================================================================
   PAGE: TOPPERS
============================================================================ */
function ToppersPage({ toppers, onSelectStudent }) {
  return (
    <div>
      <SectionTitle eyebrow="Achievement" title="Top Performers" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px,1fr))", gap: 12, marginBottom: 20 }}>
        <Card hoverable onClick={() => toppers.schoolTopper && onSelectStudent(toppers.schoolTopper.studentId)} style={{ padding: 16, background: `linear-gradient(140deg, ${C.navy}, ${C.navySoft})`, color: "#fff" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 11, fontWeight: 700, opacity: 0.85, marginBottom: 8 }}><Trophy size={14} /> SCHOOL TOPPER</div>
          <div style={{ fontSize: 16, fontWeight: 800 }}>{toppers.schoolTopper?.studentName || "—"}</div>
          <div style={{ fontSize: 12, opacity: 0.8 }}>{toppers.schoolTopper ? `${toppers.schoolTopper.class}-${toppers.schoolTopper.section} · ${fmtPct(toppers.schoolTopper.latestPct)}` : ""}</div>
        </Card>
        {toppers.mostImproved[0] && (
          <Card hoverable onClick={() => onSelectStudent(toppers.mostImproved[0].studentId)} style={{ padding: 16, background: C.greenSoft }}>
            <div style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 11, fontWeight: 700, color: C.green, marginBottom: 8 }}><Sparkles size={14} /> MOST IMPROVED</div>
            <div style={{ fontSize: 16, fontWeight: 800, color: C.text }}>{toppers.mostImproved[0].studentName}</div>
            <div style={{ fontSize: 12, color: C.subtext }}>{fmtPP(toppers.mostImproved[0].improvement)} improvement</div>
          </Card>
        )}
      </div>

      <SectionTitle title="Class Toppers" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(150px,1fr))", gap: 10, marginBottom: 20 }}>
        {Object.entries(toppers.classToppers).map(([cls, s]) => (
          <Card key={cls} hoverable onClick={() => onSelectStudent(s.studentId)} style={{ padding: 12 }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: C.subtext }}>Class {cls}</div>
            <div style={{ fontSize: 13.5, fontWeight: 800, marginTop: 3 }}>{s.studentName}</div>
            <div style={{ fontSize: 12, color: C.teal, fontWeight: 700 }}>{fmtPct(s.latestPct)}</div>
          </Card>
        ))}
      </div>

      <SectionTitle title="Subject Toppers" />
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(170px,1fr))", gap: 10, marginBottom: 20 }}>
        {Object.entries(toppers.subjectToppers).map(([subj, s]) => (
          <Card key={subj} style={{ padding: 12 }}>
            <div style={{ fontSize: 11, fontWeight: 700, color: C.subtext }}>{subj}</div>
            <div style={{ fontSize: 13.5, fontWeight: 800, marginTop: 3 }}>{s.name}</div>
            <div style={{ fontSize: 12, color: C.teal, fontWeight: 700 }}>{fmtPct(s.pct)} · {s.class}-{s.section}</div>
          </Card>
        ))}
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 16 }}>
        <Card style={{ padding: 18 }}>
          <SectionTitle title="🚀 Most Improved" />
          {toppers.mostImproved.length === 0 ? <EmptyState icon={<TrendingUp size={20} />} text="No progression data across two tests yet." /> :
            toppers.mostImproved.map((s) => (
              <div key={s.studentId} onClick={() => onSelectStudent(s.studentId)} style={{ display: "flex", justifyContent: "space-between", padding: "9px 4px", borderBottom: `1px solid ${C.border}`, cursor: "pointer", fontSize: 13 }}>
                <span style={{ fontWeight: 700 }}>{s.studentName} <span style={{ color: C.faint, fontWeight: 500 }}>· {s.class}-{s.section}</span></span>
                <span style={{ color: C.green, fontWeight: 800, fontFamily: NUMFONT }}>{fmtPP(s.improvement)}</span>
              </div>
            ))}
        </Card>
        <Card style={{ padding: 18 }}>
          <SectionTitle title="⚠️ Needs Attention" />
          {toppers.mostDeclined.length === 0 ? <EmptyState icon={<AlertTriangle size={20} />} text="No progression data across two tests yet." /> :
            toppers.mostDeclined.map((s) => (
              <div key={s.studentId} onClick={() => onSelectStudent(s.studentId)} style={{ display: "flex", justifyContent: "space-between", padding: "9px 4px", borderBottom: `1px solid ${C.border}`, cursor: "pointer", fontSize: 13 }}>
                <span style={{ fontWeight: 700 }}>{s.studentName} <span style={{ color: C.faint, fontWeight: 500 }}>· {s.class}-{s.section}</span></span>
                <span style={{ color: C.red, fontWeight: 800, fontFamily: NUMFONT }}>{fmtPP(s.improvement)}</span>
              </div>
            ))}
        </Card>
      </div>
    </div>
  );
}

/* ============================================================================
   PAGE: REPORTS
============================================================================ */
function ReportsPage({ reportSections, setReportSections, summary, classStats, sectionStats, subjectStats, toppers, riskStudents, settings, onExportCSV, onExportClassCSV }) {
  const toggle = (k) => setReportSections((r) => ({ ...r, [k]: !r[k] }));
  const labels = {
    overview: "School Overview", class: "Class Analysis", section: "Section Analysis", subject: "Subject Analysis",
    student: "Student Analysis", progress: "Test 1 vs Test 2", toppers: "Top Performers", intervention: "Students Requiring Intervention",
  };

  const insights = useMemo(() => {
    const positives = [];
    const concerns = [];
    const improvedClasses = classStats.filter((c) => c.change !== null && c.change > 0).length;
    const improvedSubjects = subjectStats.filter((s) => s.change !== null && s.change > 0).length;
    if (improvedClasses) positives.push(`${improvedClasses} class(es) improved between tests.`);
    if (improvedSubjects) positives.push(`${improvedSubjects} subject(s) show improved averages.`);
    if (toppers.mostImproved.length) positives.push(`${toppers.mostImproved.filter(s=>s.improvement>0).length} student(s) showed significant improvement.`);
    const belowBenchmark = sectionStats.filter((s) => s.avg !== null && s.avg < settings.benchmark).length;
    if (belowBenchmark) concerns.push(`${belowBenchmark} section(s) are below the school benchmark of ${settings.benchmark}%.`);
    const decliningSubjects = subjectStats.filter((s) => s.change !== null && s.change < -2);
    decliningSubjects.forEach((s) => concerns.push(`${s.subject} has declined by ${Math.abs(round1(s.change))} percentage points.`));
    if (riskStudents.length) concerns.push(`${riskStudents.length} student(s) require academic intervention.`);
    return { positives, concerns, improvedClasses, improvedSubjects };
  }, [classStats, subjectStats, sectionStats, toppers, riskStudents, settings]);

  const printReport = () => window.print();

  return (
    <div>
      <SectionTitle eyebrow="Report Builder" title="Build a Management Report" />
      <Card style={{ padding: 18, marginBottom: 18 }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: C.subtext, marginBottom: 10 }}>Select sections to include</div>
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(200px,1fr))", gap: 10, marginBottom: 16 }}>
          {Object.entries(labels).map(([k, label]) => (
            <label key={k} style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13, cursor: "pointer" }}>
              <input type="checkbox" checked={reportSections[k]} onChange={() => toggle(k)} /> {label}
            </label>
          ))}
        </div>
        <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
          <button onClick={printReport} style={{ display: "flex", alignItems: "center", gap: 7, background: C.navy, color: "#fff", border: "none", borderRadius: 9, padding: "10px 16px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}><Printer size={14} /> Print / Save as PDF</button>
          <button onClick={onExportCSV} style={{ display: "flex", alignItems: "center", gap: 7, background: "#fff", color: C.navy, border: `1px solid ${C.border}`, borderRadius: 9, padding: "10px 16px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}><Download size={14} /> Export Students CSV</button>
          <button onClick={onExportClassCSV} style={{ display: "flex", alignItems: "center", gap: 7, background: "#fff", color: C.navy, border: `1px solid ${C.border}`, borderRadius: 9, padding: "10px 16px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}><Download size={14} /> Export Class CSV</button>
        </div>
      </Card>

      <Card style={{ padding: 22 }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: C.teal, textTransform: "uppercase", letterSpacing: 0.6, marginBottom: 4 }}>Management Insights</div>
        <div style={{ fontSize: 17, fontWeight: 800, color: C.navy, marginBottom: 14 }}>{settings.schoolName} — {settings.session}</div>

        {reportSections.overview && (
          <div style={{ marginBottom: 16 }}>
            <div style={{ fontWeight: 700, fontSize: 13.5, marginBottom: 5 }}>Overall Performance</div>
            <div style={{ fontSize: 13, color: C.subtext, lineHeight: 1.6 }}>
              School average is {fmtPct(summary.overallPct)}{summary.testSeries.length > 1 ? ` (${summary.testSeries[0].test}: ${summary.testSeries[0].value}% → ${summary.testSeries[summary.testSeries.length-1].test}: ${summary.testSeries[summary.testSeries.length-1].value}%)` : ""}, with a pass percentage of {fmtPct(summary.passPct)} across {summary.studentCount} students.
            </div>
          </div>
        )}

        {(reportSections.overview || reportSections.progress) && (
          <div style={{ marginBottom: 16 }}>
            <div style={{ fontWeight: 700, fontSize: 13.5, marginBottom: 5 }}>Positive Trends</div>
            {insights.positives.length ? <ul style={{ margin: 0, paddingLeft: 18, fontSize: 13, color: C.subtext, lineHeight: 1.7 }}>{insights.positives.map((p, i) => <li key={i}>{p}</li>)}</ul> : <div style={{ fontSize: 13, color: C.faint }}>No notable positive trend detected yet.</div>}
          </div>
        )}

        {reportSections.intervention && (
          <div style={{ marginBottom: 16 }}>
            <div style={{ fontWeight: 700, fontSize: 13.5, marginBottom: 5 }}>Areas of Concern</div>
            {insights.concerns.length ? <ul style={{ margin: 0, paddingLeft: 18, fontSize: 13, color: C.subtext, lineHeight: 1.7 }}>{insights.concerns.map((c, i) => <li key={i}>{c}</li>)}</ul> : <div style={{ fontSize: 13, color: C.faint }}>No significant concerns identified.</div>}
          </div>
        )}

        {reportSections.toppers && toppers.schoolTopper && (
          <div style={{ marginBottom: 16 }}>
            <div style={{ fontWeight: 700, fontSize: 13.5, marginBottom: 5 }}>Top Performer</div>
            <div style={{ fontSize: 13, color: C.subtext }}>{toppers.schoolTopper.studentName} ({toppers.schoolTopper.class}-{toppers.schoolTopper.section}) leads the school with {fmtPct(toppers.schoolTopper.latestPct)}.</div>
          </div>
        )}

        <div>
          <div style={{ fontWeight: 700, fontSize: 13.5, marginBottom: 5 }}>Recommended Priorities</div>
          <ol style={{ margin: 0, paddingLeft: 18, fontSize: 13, color: C.subtext, lineHeight: 1.7 }}>
            {[...sectionStats].filter(s=>s.avg!==null).sort((a,b)=>a.avg-b.avg).slice(0,1).map(s => <li key={s.label}>Focus on Class {s.label}, currently averaging {fmtPct(s.avg)}.</li>)}
            {[...subjectStats].filter(s=>s.change!==null).sort((a,b)=>a.change-b.change).slice(0,1).map(s => s.change < 0 && <li key={s.subject}>Review {s.subject} performance, which declined by {Math.abs(round1(s.change))} percentage points.</li>)}
            {riskStudents.length > 0 && <li>Provide remedial support to the {riskStudents.length} identified at-risk students.</li>}
            <li>Monitor students with significant test-to-test decline in the Intervention section.</li>
          </ol>
        </div>
      </Card>
    </div>
  );
}

/* ============================================================================
   PAGE: SETTINGS
============================================================================ */
function SettingsPage({ settings, setSettings, isDemo, onNewUpload, recordCount, studentCount }) {
  const field = (key, label, type = "text") => (
    <div style={{ marginBottom: 14 }}>
      <div style={{ fontSize: 12, fontWeight: 700, color: C.text, marginBottom: 5 }}>{label}</div>
      <input
        type={type} value={settings[key]}
        onChange={(e) => setSettings((s) => ({ ...s, [key]: type === "number" ? Number(e.target.value) : e.target.value }))}
        style={{ width: "100%", border: `1px solid ${C.border}`, borderRadius: 8, padding: "9px 11px", fontSize: 13.5 }}
      />
    </div>
  );
  return (
    <div style={{ maxWidth: 640 }}>
      <SectionTitle eyebrow="Personalisation" title="Dashboard Settings" />
      <Card style={{ padding: 18, marginBottom: 16 }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: C.subtext, textTransform: "uppercase", marginBottom: 12 }}>School Identity</div>
        {field("schoolName", "School Name")}
        {field("session", "Academic Session")}
      </Card>
      <Card style={{ padding: 18, marginBottom: 16 }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: C.subtext, textTransform: "uppercase", marginBottom: 12 }}>Performance Thresholds</div>
        <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: 14 }}>
          {field("passMark", "Pass Percentage (%)", "number")}
          {field("distinctionThreshold", "Distinction Threshold (%)", "number")}
          {field("riskThreshold", "At-Risk Threshold (%)", "number")}
          {field("declineThreshold", "Significant Decline (pp)", "number")}
          {field("benchmark", "School Benchmark (%)", "number")}
        </div>
      </Card>
      <Card style={{ padding: 18, marginBottom: 16 }}>
        <div style={{ fontSize: 12, fontWeight: 700, color: C.subtext, textTransform: "uppercase", marginBottom: 10 }}>Data &amp; Privacy</div>
        <div style={{ fontSize: 12.5, color: C.subtext, lineHeight: 1.7, marginBottom: 12 }}>
          {isDemo ? "You're currently viewing demo data." : `${recordCount} records loaded for ${studentCount} students.`} All data is processed only in this session and is never used for training. Use the button below to clear it.
        </div>
        <button onClick={onNewUpload} style={{ display: "flex", alignItems: "center", gap: 7, background: C.redSoft, color: C.red, border: "none", borderRadius: 9, padding: "9px 14px", fontSize: 13, fontWeight: 700, cursor: "pointer" }}>
          <Trash2 size={14} /> Delete data &amp; upload new file
        </button>
      </Card>
    </div>
  );
}
