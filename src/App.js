import React, { useState, useRef, useCallback, useEffect } from "react";
import * as XLSX from "xlsx";

// ─── UID counter ────────────────────────────────────────────────────────────
let _uid = 0;
function uid() { return ++_uid; }

// ─── Levenshtein ─────────────────────────────────────────────────────────────
function levenshtein(a, b) {
  const m = a.length, n = b.length;
  const dp = Array.from({ length: m + 1 }, (_, i) => [i, ...Array(n).fill(0)]);
  for (let j = 0; j <= n; j++) dp[0][j] = j;
  for (let i = 1; i <= m; i++)
    for (let j = 1; j <= n; j++)
      dp[i][j] = a[i-1] === b[j-1]
        ? dp[i-1][j-1]
        : 1 + Math.min(dp[i-1][j], dp[i][j-1], dp[i-1][j-1]);
  return dp[m][n];
}
function similarity(a, b) {
  if (!a && !b) return 1;
  if (!a || !b) return 0;
  const maxLen = Math.max(a.length, b.length);
  return (maxLen - levenshtein(a, b)) / maxLen;
}

// ─── Canonical fields ─────────────────────────────────────────────────────────
const CANONICAL_FIELDS = [
  { key: "email",     label: "Email",        aliases: ["email","e-mail","mail","email address","work email","contact email","e mail"] },
  { key: "firstName", label: "First Name",   aliases: ["first name","firstname","given name","fname","forename","first"] },
  { key: "lastName",  label: "Last Name",    aliases: ["last name","lastname","surname","family name","lname","last"] },
  { key: "fullName",  label: "Full Name",    aliases: ["full name","name","person","people","contact name","investor name","participant","contact"] },
  { key: "company",   label: "Company",      aliases: ["company","firm","organization","account","fund","investors","allocators","managers","lp","gp","sponsor","hedge fund","pe firm","vc fund","family office","ria","portco","asset manager","endowment","pension fund","wealth manager","placement agent","portfolio manager","employer","institution","org"] },
  { key: "phone",     label: "Phone",        aliases: ["phone","telephone","mobile","cell","direct","work phone","phone number","tel"] },
  { key: "city",      label: "City",         aliases: ["city","town","municipality","metro"] },
  { key: "state",     label: "State",        aliases: ["state","province","region","territory"] },
  { key: "country",   label: "Country",      aliases: ["country","nation","geography","domicile","jurisdiction"] },
  { key: "jobTitle",  label: "Job Title",    aliases: ["title","job title","position","role","designation","occupation","job","function"] },
];

function detectFieldType(header) {
  const h = header.toLowerCase().trim();
  let best = null, bestSim = 0;
  for (const cf of CANONICAL_FIELDS) {
    for (const alias of cf.aliases) {
      const s = similarity(h, alias);
      if (s > bestSim) { bestSim = s; best = cf.key; }
    }
  }
  return bestSim >= 0.72 ? best : null;
}

// ─── Company normalization ───────────────────────────────────────────────────
const CORP_SUFFIXES = [
  "incorporated","corporation","inc","corp",
  "limited","ltd","ltda","lmtd","lmt","lltd","plc","pte","pvt","private limited",
  "llc","l l c","llp","lp","l p","gp","g p","partnership","partners",
  "company","co","group","holdings","holdco","enterprise","solutions","services",
  "fund","capital","cap","management","mgmt","mgt","asset management","investments",
  "advisors","advisory","wealth management","equity","ventures","vc","associates",
  "securities","financial","trust","family office","bank","bancorp","credit union",
  "gmbh","ag","sa","srl","bv","nv","oy","ab","kk","pty","pty ltd",
  "international","intl","global","national",
];
function normalizeCompany(name) {
  if (!name) return "";
  let s = name.toLowerCase().trim();
  s = s.replace(/[.,'"()&@#%*]/g, " ");
  for (let pass = 0; pass < 4; pass++) {
    for (const suf of CORP_SUFFIXES) {
      const re = new RegExp(`\\b${suf.replace(/ /g,"\\s+")}\\s*$`);
      s = s.replace(re, "");
    }
    s = s.trim().replace(/[,.\s]+$/, "").trim();
  }
  return s.replace(/\s+/g, " ").trim();
}

// ─── Header auto-detect ──────────────────────────────────────────────────────
function findHeaderRow(rows) {
  for (let i = 0; i < Math.min(15, rows.length); i++) {
    const nonEmpty = rows[i].filter(c => c !== null && c !== undefined && String(c).trim() !== "");
    if (nonEmpty.length >= 4) return i;
  }
  return 0;
}

// ─── Color palette ───────────────────────────────────────────────────────────
const FILE_COLORS = [
  "#2563eb","#16a34a","#dc2626","#d97706","#7c3aed","#0891b2","#be185d","#65a30d",
];

// ─── Styles ──────────────────────────────────────────────────────────────────
const S = {
  app: { fontFamily: "'Inter', system-ui, sans-serif", background: "#f8fafc", minHeight: "100vh", padding: "32px 16px", color: "#1e293b" },
  container: { maxWidth: 960, margin: "0 auto" },
  header: { marginBottom: 32 },
  h1: { fontSize: 26, fontWeight: 700, letterSpacing: "-0.5px", margin: 0, color: "#0f172a" },
  subtitle: { fontSize: 13, color: "#64748b", marginTop: 4 },
  section: { background: "#fff", border: "1px solid #e2e8f0", borderRadius: 10, padding: "24px 28px", marginBottom: 20 },
  sectionLabel: { fontSize: 11, fontWeight: 700, letterSpacing: "1.5px", textTransform: "uppercase", color: "#94a3b8", marginBottom: 16, display: "flex", alignItems: "center", gap: 8 },
  sectionNum: { background: "#f1f5f9", borderRadius: "50%", width: 20, height: 20, display: "inline-flex", alignItems: "center", justifyContent: "center", fontSize: 10, fontWeight: 800, color: "#64748b" },
  divider: { border: "none", borderTop: "1px solid #f1f5f9", margin: "0 -28px 20px", padding: "0 28px" },
  // Drop zone
  dropZone: (dragging) => ({ border: `2px dashed ${dragging ? "#2563eb" : "#cbd5e1"}`, borderRadius: 8, padding: "32px 24px", textAlign: "center", cursor: "pointer", background: dragging ? "#eff6ff" : "#f8fafc", transition: "all 0.15s" }),
  dropText: { fontSize: 14, color: "#64748b", margin: 0 },
  // File cards
  fileCard: (color) => ({ border: `2px solid ${color}20`, borderLeft: `4px solid ${color}`, borderRadius: 8, padding: "14px 16px", marginBottom: 10, background: "#fff", position: "relative" }),
  fileCardTitle: { fontWeight: 600, fontSize: 13, color: "#1e293b", display: "flex", alignItems: "center", gap: 8 },
  colorDot: (color) => ({ width: 8, height: 8, borderRadius: "50%", background: color, display: "inline-block", flexShrink: 0 }),
  pill: (variant) => ({
    display: "inline-flex", alignItems: "center", gap: 4, borderRadius: 20,
    padding: "2px 10px", fontSize: 11, fontWeight: 600, margin: "2px 3px",
    ...(variant === "source" ? { background: "#eff6ff", color: "#2563eb", border: "1px solid #bfdbfe" } :
        variant === "compare" ? { background: "#f0fdf4", color: "#16a34a", border: "1px solid #bbf7d0" } :
        variant === "field" ? { background: "#f8fafc", color: "#475569", border: "1px solid #e2e8f0" } :
        variant === "company" ? { background: "#fefce8", color: "#92400e", border: "1px solid #fde68a" } :
        { background: "#f1f5f9", color: "#64748b", border: "1px solid #e2e8f0" }),
  }),
  // Buttons
  btn: (variant = "default", size = "md") => ({
    cursor: "pointer", border: "none", borderRadius: 6, fontWeight: 600,
    fontSize: size === "sm" ? 11 : 13,
    padding: size === "sm" ? "4px 10px" : "8px 16px",
    transition: "all 0.1s",
    ...(variant === "primary" ? { background: "#2563eb", color: "#fff" } :
        variant === "danger" ? { background: "#fee2e2", color: "#dc2626" } :
        variant === "ghost" ? { background: "transparent", color: "#64748b", padding: size === "sm" ? "4px 6px" : "8px 10px" } :
        { background: "#f1f5f9", color: "#374151" }),
  }),
  // Steps
  stepRow: { display: "flex", alignItems: "flex-start", gap: 8, marginBottom: 8 },
  stepBox: { flex: 1, border: "1px solid #e2e8f0", borderRadius: 8, padding: "10px 14px", background: "#fafafa" },
  // Table
  table: { width: "100%", borderCollapse: "collapse", fontSize: 12 },
  th: { background: "#f8fafc", borderBottom: "2px solid #e2e8f0", padding: "8px 12px", textAlign: "left", fontWeight: 600, color: "#475569", position: "sticky", top: 0, zIndex: 1 },
  td: (alt) => ({ padding: "7px 12px", borderBottom: "1px solid #f1f5f9", background: alt ? "#f8fafc" : "#fff", color: "#374151" }),
  // Select / Input
  select: { border: "1px solid #e2e8f0", borderRadius: 6, padding: "6px 10px", fontSize: 12, color: "#374151", background: "#fff", cursor: "pointer" },
  input: { border: "1px solid #e2e8f0", borderRadius: 6, padding: "6px 10px", fontSize: 12, color: "#374151", background: "#fff", outline: "none" },
  // Query box
  queryBox: { background: "#1e293b", borderRadius: 8, padding: "14px 18px", color: "#e2e8f0", fontFamily: "monospace", fontSize: 12, lineHeight: 1.7 },
  // Result
  resultBadge: (mode) => ({
    display: "inline-flex", alignItems: "center", gap: 6, borderRadius: 20,
    padding: "4px 12px", fontSize: 12, fontWeight: 700,
    background: mode === "NOT_ANY" ? "#fff7ed" : mode === "NOT_ALL" ? "#fefce8" : mode === "IS_ANY" ? "#f0fdf4" : "#eff6ff",
    color: mode === "NOT_ANY" ? "#c2410c" : mode === "NOT_ALL" ? "#854d0e" : mode === "IS_ANY" ? "#15803d" : "#1d4ed8",
    border: `1px solid ${mode === "NOT_ANY" ? "#fed7aa" : mode === "NOT_ALL" ? "#fde68a" : mode === "IS_ANY" ? "#bbf7d0" : "#bfdbfe"}`,
  }),
};

// ─── Subcomponents ────────────────────────────────────────────────────────────
function Divider() {
  return <hr style={S.divider} />;
}

function SectionLabel({ num, children }) {
  return (
    <div style={S.sectionLabel}>
      <span style={S.sectionNum}>{num}</span>
      {children}
    </div>
  );
}

function ColorDot({ color }) {
  return <span style={S.colorDot(color)} />;
}

function Pill({ variant, children, onRemove }) {
  return (
    <span style={S.pill(variant)}>
      {children}
      {onRemove && (
        <span onClick={onRemove} style={{ cursor: "pointer", marginLeft: 2, opacity: 0.6 }}>✕</span>
      )}
    </span>
  );
}

// ─── Main App ────────────────────────────────────────────────────────────────
export default function App() {
  // Files
  const [files, setFiles] = useState([]); // { id, name, role, color, headers, rows, fieldMap }
  const [draggingOver, setDraggingOver] = useState(false);
  const fileInputRef = useRef();

  // Match steps: [{ id, fields: [canonicalKey] }]
  const [steps, setSteps] = useState([
    { id: uid(), fields: ["email"] },
    { id: uid(), fields: ["firstName", "lastName"] },
    { id: uid(), fields: ["company"] },
  ]);
  const [stepStrategy, setStepStrategy] = useState("OR");
  const [valueMatching, setValueMatching] = useState("exact");
  const [resultLogic, setResultLogic] = useState("NOT_ANY");

  // Output
  const [outputFileId, setOutputFileId] = useState(null);
  const [outputFileName, setOutputFileName] = useState("Comparison_Result");

  // Filters
  const [filtersEnabled, setFiltersEnabled] = useState(false);
  const [filterGroupCombinator, setFilterGroupCombinator] = useState("AND");
  const [filterGroups, setFilterGroups] = useState([
    { id: uid(), combinator: "AND", filters: [{ id: uid(), col: "", op: "contains", val: "" }] }
  ]);

  // Results
  const [results, setResults] = useState(null);
  const [running, setRunning] = useState(false);

  // Drag-for-steps
  const dragStepIdx = useRef(null);

  // ── File processing ─────────────────────────────────────────────────────
  function processFile(file, colorIdx) {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        const data = e.target.result;
        let wb;
        try { wb = XLSX.read(data, { type: "array" }); }
        catch { resolve(null); return; }
        const ws = wb.Sheets[wb.SheetNames[0]];
        const raw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: "" });
        const headerRowIdx = findHeaderRow(raw);
        const headers = raw[headerRowIdx].map(h => String(h).trim());
        const rows = raw.slice(headerRowIdx + 1).filter(r => r.some(c => c !== "" && c !== null && c !== undefined));
        const fieldMap = {};
        headers.forEach((h, i) => {
          const detected = detectFieldType(h);
          if (detected) fieldMap[detected] = i;
        });
        resolve({
          id: uid(),
          name: file.name,
          role: "compare",
          color: FILE_COLORS[colorIdx % FILE_COLORS.length],
          headers,
          rows,
          fieldMap,
        });
      };
      reader.readAsArrayBuffer(file);
    });
  }

  async function addFiles(fileList) {
    const newFiles = [];
    for (let i = 0; i < fileList.length; i++) {
      const f = fileList[i];
      if (!f.name.match(/\.(xlsx|xls|csv)$/i)) continue;
      const parsed = await processFile(f, files.length + newFiles.length);
      if (parsed) newFiles.push(parsed);
    }
    setFiles(prev => {
      const updated = [...prev, ...newFiles];
      // Auto-assign first file as source if none
      const hasSource = updated.some(f => f.role === "source");
      if (!hasSource && updated.length > 0) updated[0] = { ...updated[0], role: "source" };
      return updated;
    });
  }

  function handleDrop(e) {
    e.preventDefault();
    setDraggingOver(false);
    addFiles(e.dataTransfer.files);
  }

  function setRole(id, role) {
    setFiles(prev => prev.map(f => {
      if (f.id === id) return { ...f, role };
      if (role === "source" && f.role === "source") return { ...f, role: "compare" };
      return f;
    }));
  }

  function removeFile(id) {
    setFiles(prev => {
      const updated = prev.filter(f => f.id !== id);
      if (updated.length > 0 && !updated.some(f => f.role === "source")) {
        updated[0] = { ...updated[0], role: "source" };
      }
      return updated;
    });
  }

  const sourceFile = files.find(f => f.role === "source");
  const compareFiles = files.filter(f => f.role === "compare");

  // ── Steps management ────────────────────────────────────────────────────
  const allUsedFields = steps.flatMap(s => s.fields);
  const unusedFields = CANONICAL_FIELDS.filter(cf => !allUsedFields.includes(cf.key));

  function addFieldToStep(stepId, fieldKey) {
    setSteps(prev => prev.map(s => s.id === stepId ? { ...s, fields: [...s.fields, fieldKey] } : s));
  }
  function removeFieldFromStep(stepId, fieldKey) {
    setSteps(prev => prev.map(s => {
      if (s.id !== stepId) return s;
      const fields = s.fields.filter(f => f !== fieldKey);
      return { ...s, fields };
    }).filter(s => s.fields.length > 0));
  }
  function unlinkField(stepId, fieldKey) {
    setSteps(prev => {
      const idx = prev.findIndex(s => s.id === stepId);
      const step = prev[idx];
      const remaining = step.fields.filter(f => f !== fieldKey);
      const newStep = { id: uid(), fields: [fieldKey] };
      const updated = [...prev];
      updated[idx] = { ...step, fields: remaining };
      updated.splice(idx + 1, 0, newStep);
      return updated.filter(s => s.fields.length > 0);
    });
  }
  function removeStep(stepId) {
    setSteps(prev => prev.filter(s => s.id !== stepId));
  }
  function addNewStep(fieldKey) {
    setSteps(prev => [...prev, { id: uid(), fields: [fieldKey] }]);
  }
  function moveStep(idx, dir) {
    setSteps(prev => {
      const arr = [...prev];
      const target = idx + dir;
      if (target < 0 || target >= arr.length) return arr;
      [arr[idx], arr[target]] = [arr[target], arr[idx]];
      return arr;
    });
  }
  function onStepDragStart(idx) { dragStepIdx.current = idx; }
  function onStepDragOver(e, idx) { e.preventDefault(); }
  function onStepDrop(e, idx) {
    e.preventDefault();
    const from = dragStepIdx.current;
    if (from === null || from === idx) return;
    setSteps(prev => {
      const arr = [...prev];
      const [moved] = arr.splice(from, 1);
      arr.splice(idx, 0, moved);
      return arr;
    });
    dragStepIdx.current = null;
  }

  // ── Output file ─────────────────────────────────────────────────────────
  useEffect(() => {
    if (!outputFileId && sourceFile) setOutputFileId(sourceFile.id);
  }, [sourceFile]);

  const outputFile = files.find(f => f.id === outputFileId) || sourceFile;

  // ── Filter management ───────────────────────────────────────────────────
  function addFilterGroup() {
    setFilterGroups(prev => [...prev, { id: uid(), combinator: "AND", filters: [{ id: uid(), col: "", op: "contains", val: "" }] }]);
  }
  function removeFilterGroup(gid) {
    setFilterGroups(prev => prev.filter(g => g.id !== gid));
  }
  function updateGroupCombinator(gid, val) {
    setFilterGroups(prev => prev.map(g => g.id === gid ? { ...g, combinator: val } : g));
  }
  function addFilter(gid) {
    setFilterGroups(prev => prev.map(g => g.id === gid ? { ...g, filters: [...g.filters, { id: uid(), col: "", op: "contains", val: "" }] } : g));
  }
  function removeFilter(gid, fid) {
    setFilterGroups(prev => prev.map(g => g.id === gid ? { ...g, filters: g.filters.filter(f => f.id !== fid) } : g).filter(g => g.filters.length > 0));
  }
  function updateFilter(gid, fid, key, val) {
    setFilterGroups(prev => prev.map(g => g.id === gid ? { ...g, filters: g.filters.map(f => f.id === fid ? { ...f, [key]: val } : f) } : g));
  }

  // ── Column type inference ───────────────────────────────────────────────
  function inferColType(colIdx, rows) {
    const sample = rows.slice(0, 20).map(r => r[colIdx]).filter(v => v !== "" && v !== null && v !== undefined);
    if (sample.length === 0) return "text";
    const numCount = sample.filter(v => !isNaN(parseFloat(String(v)))).length;
    return numCount / sample.length >= 0.7 ? "number" : "text";
  }

  // ── Plain-English query ─────────────────────────────────────────────────
  function buildQuery() {
    if (!sourceFile || compareFiles.length === 0) return null;
    const modeLabel = { NOT_ANY: "IS NOT in any of", NOT_ALL: "IS NOT in all of", IS_ANY: "IS in any of", IS_ALL: "IS in all of" }[resultLogic];
    const compareNames = compareFiles.map(f => f.name).join(", ");
    const stepsStr = steps.map(s => s.fields.map(fk => CANONICAL_FIELDS.find(c => c.key === fk)?.label || fk).join(" + ")).join(" → ");
    return `Show everyone in ${sourceFile.name} who ${modeLabel}: ${compareNames} — ${stepStrategy} across: [${stepsStr}] · ${valueMatching} · company names normalized`;
  }

  // ── Match logic ─────────────────────────────────────────────────────────
  function getVal(row, headers, fieldKey, fileFieldMap) {
    const idx = fileFieldMap[fieldKey];
    if (idx === undefined) return null;
    const v = row[idx];
    if (v === null || v === undefined || v === "") return null;
    let s = String(v).trim().toLowerCase();
    if (fieldKey === "company") s = normalizeCompany(s);
    return s;
  }

  function valuesMatch(a, b, fieldKey) {
    if (a === null || b === null) return false;
    if (valueMatching === "exact") return a === b;
    // fuzzy
    const threshold = (a.length <= 6 || b.length <= 6) ? 0.90 : 0.82;
    return similarity(a, b) >= threshold;
  }

  function rowMatchesStep(sourceRow, sourceFile, step, compareRow, compareFile) {
    for (const fieldKey of step.fields) {
      const sv = getVal(sourceRow, sourceFile.headers, fieldKey, sourceFile.fieldMap);
      const cv = getVal(compareRow, compareFile.headers, fieldKey, compareFile.fieldMap);
      if (sv === null || cv === null) {
        if (stepStrategy === "AND") continue; // skip missing fields in AND mode
        return false;
      }
      if (!valuesMatch(sv, cv, fieldKey)) return false;
    }
    return true;
  }

  function rowMatchesCompareFile(sourceRow, compareFile) {
    for (const step of steps) {
      let stepMatched = false;
      for (const compareRow of compareFile.rows) {
        if (rowMatchesStep(sourceRow, sourceFile, step, compareRow, compareFile)) {
          stepMatched = true; break;
        }
      }
      if (stepStrategy === "AND") {
        if (!stepMatched) return false;
      } else {
        if (stepMatched) return true;
      }
    }
    return stepStrategy === "AND";
  }

  function applyFilters(rows, headers) {
    if (!filtersEnabled) return rows;
    const activeGroups = filterGroups.filter(g => g.filters.some(f => f.col !== ""));
    if (activeGroups.length === 0) return rows;

    return rows.filter(row => {
      const groupResults = activeGroups.map(group => {
        const filterResults = group.filters.filter(f => f.col !== "").map(f => {
          const colIdx = headers.indexOf(f.col);
          if (colIdx === -1) return true;
          const rawVal = row[colIdx];
          const cellStr = rawVal !== null && rawVal !== undefined ? String(rawVal).toLowerCase() : "";
          const fVal = (f.val || "").toLowerCase();
          const colType = inferColType(colIdx, outputFile?.rows || []);

          switch (f.op) {
            case "contains": return cellStr.includes(fVal);
            case "does not contain": return !cellStr.includes(fVal);
            case "equals": return cellStr === fVal;
            case "does not equal": return cellStr !== fVal;
            case "starts with": return cellStr.startsWith(fVal);
            case "ends with": return cellStr.endsWith(fVal);
            case "is empty": return cellStr === "";
            case "is not empty": return cellStr !== "";
            case ">": return parseFloat(String(rawVal)) > parseFloat(fVal);
            case ">=": return parseFloat(String(rawVal)) >= parseFloat(fVal);
            case "<": return parseFloat(String(rawVal)) < parseFloat(fVal);
            case "<=": return parseFloat(String(rawVal)) <= parseFloat(fVal);
            default: return true;
          }
        });
        if (group.combinator === "AND") return filterResults.every(Boolean);
        return filterResults.some(Boolean);
      });
      if (filterGroupCombinator === "AND") return groupResults.every(Boolean);
      return groupResults.some(Boolean);
    });
  }

  // ── Run comparison ──────────────────────────────────────────────────────
  function runComparison() {
    if (!sourceFile || compareFiles.length === 0) return;
    setRunning(true);
    setTimeout(() => {
      const matchMatrix = sourceFile.rows.map(sourceRow => {
        return compareFiles.map(cf => rowMatchesCompareFile(sourceRow, cf));
      });

      const filtered = sourceFile.rows.map((row, i) => {
        const matches = matchMatrix[i];
        const inAny = matches.some(Boolean);
        const inAll = matches.every(Boolean);
        let include = false;
        if (resultLogic === "NOT_ANY") include = !inAny;
        else if (resultLogic === "NOT_ALL") include = !inAll;
        else if (resultLogic === "IS_ANY") include = inAny;
        else if (resultLogic === "IS_ALL") include = inAll;
        return include ? row : null;
      }).filter(Boolean);

      // Map to output file
      let outputRows;
      if (outputFile && outputFile.id !== sourceFile.id) {
        // Use output file's rows that match source filtered rows... just use them directly
        outputRows = filtered;
      } else {
        outputRows = filtered;
      }

      const afterFilters = applyFilters(outputRows, outputFile?.headers || sourceFile.headers);

      setResults({
        headers: outputFile?.headers || sourceFile.headers,
        rows: afterFilters,
        total: sourceFile.rows.length,
        matched: afterFilters.length,
        excluded: sourceFile.rows.length - afterFilters.length,
        mode: resultLogic,
        filtersApplied: filtersEnabled,
      });
      setRunning(false);
    }, 10);
  }

  // ── Download ─────────────────────────────────────────────────────────────
  function downloadResult() {
    if (!results) return;
    const wsData = [results.headers, ...results.rows];
    const ws = XLSX.utils.aoa_to_sheet(wsData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Results");
    XLSX.writeFile(wb, `${outputFileName || "Comparison_Result"}.xlsx`);
  }

  // ── Result mode labels ───────────────────────────────────────────────────
  const resultModeOptions = [
    { value: "NOT_ANY", label: "🚫 NOT in any", desc: "Missing from ALL comparison files" },
    { value: "NOT_ALL", label: "⚠️ NOT in all", desc: "Missing from at least one" },
    { value: "IS_ANY",  label: "✅ IS in any",  desc: "Found in at least one" },
    { value: "IS_ALL",  label: "🎯 IS in all",  desc: "Found in every comparison file" },
  ];

  const canRun = sourceFile && compareFiles.length > 0;
  const query = buildQuery();

  // ── Text operators ───────────────────────────────────────────────────────
  const TEXT_OPS = ["contains","does not contain","equals","does not equal","starts with","ends with","is empty","is not empty"];
  const NUM_OPS = ["equals","does not equal","is empty","is not empty",">",">=","<","<="];

  function getOpsForCol(col) {
    if (!outputFile) return TEXT_OPS;
    const idx = (outputFile.headers || []).indexOf(col);
    if (idx === -1) return TEXT_OPS;
    const t = inferColType(idx, outputFile.rows);
    return t === "number" ? [...TEXT_OPS, ...NUM_OPS.filter(o => [">",">=","<","<="].includes(o))] : TEXT_OPS;
  }

  // ─────────────────────────────────────────────────────────────────────────
  return (
    <div style={S.app}>
      <div style={S.container}>
        {/* Header */}
        <div style={S.header}>
          <h1 style={S.h1}>List Comparison Tool</h1>
          <p style={S.subtitle}>Compare contact &amp; company lists across multiple files — all in-browser, no server</p>
        </div>

        {/* ── SECTION 1: Files ── */}
        <div style={S.section}>
          <SectionLabel num="1">FILES</SectionLabel>

          {/* Drop zone */}
          <div
            style={S.dropZone(draggingOver)}
            onDragOver={e => { e.preventDefault(); setDraggingOver(true); }}
            onDragLeave={() => setDraggingOver(false)}
            onDrop={handleDrop}
            onClick={() => fileInputRef.current.click()}
          >
            <p style={S.dropText}>
              📂 Drag &amp; drop <strong>.xlsx / .xls / .csv</strong> files here, or click to browse
            </p>
            <p style={{ ...S.dropText, fontSize: 11, marginTop: 4 }}>Multiple files supported</p>
          </div>
          <input ref={fileInputRef} type="file" accept=".xlsx,.xls,.csv" multiple style={{ display: "none" }}
            onChange={e => addFiles(e.target.files)} />

          {/* File cards */}
          {files.length > 0 && (
            <div style={{ marginTop: 16 }}>
              {files.map(f => (
                <div key={f.id} style={S.fileCard(f.color)}>
                  <div style={{ display: "flex", alignItems: "flex-start", justifyContent: "space-between" }}>
                    <div style={S.fileCardTitle}>
                      <ColorDot color={f.color} />
                      {f.name}
                    </div>
                    <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
                      <span style={{ fontSize: 11, color: "#94a3b8" }}>{f.rows.length} rows · {f.headers.length} cols</span>
                      <button style={S.btn("ghost","sm")} onClick={() => removeFile(f.id)}>✕</button>
                    </div>
                  </div>

                  {/* Role */}
                  <div style={{ marginTop: 10, display: "flex", gap: 8, alignItems: "center" }}>
                    <span style={{ fontSize: 11, color: "#94a3b8", fontWeight: 600 }}>ROLE</span>
                    <button
                      style={{ ...S.btn(f.role === "source" ? "primary" : "default", "sm"), opacity: f.role === "source" ? 1 : 0.7 }}
                      onClick={() => setRole(f.id, "source")}
                    >Source</button>
                    <button
                      style={{ ...S.btn(f.role === "compare" ? "primary" : "default", "sm"), opacity: f.role === "compare" ? 1 : 0.7 }}
                      onClick={() => setRole(f.id, "compare")}
                    >Compare against</button>
                  </div>

                  {/* Field mappings */}
                  <div style={{ marginTop: 10 }}>
                    <span style={{ fontSize: 11, color: "#94a3b8", fontWeight: 600 }}>DETECTED FIELDS </span>
                    {Object.entries(f.fieldMap).map(([fieldKey, colIdx]) => {
                      const cf = CANONICAL_FIELDS.find(c => c.key === fieldKey);
                      return (
                        <Pill key={fieldKey} variant={fieldKey === "company" ? "company" : "field"}>
                          {f.headers[colIdx]} → <strong>{cf?.label || fieldKey}</strong>
                          {fieldKey === "company" && " 🔧"}
                        </Pill>
                      );
                    })}
                    {Object.keys(f.fieldMap).length === 0 && (
                      <span style={{ fontSize: 11, color: "#ef4444" }}>No fields auto-detected</span>
                    )}
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>

        {/* ── SECTION 2: Match Rules ── */}
        <div style={S.section}>
          <SectionLabel num="2">MATCH RULES</SectionLabel>

          {/* Strategy + Value Matching */}
          <div style={{ display: "flex", gap: 16, marginBottom: 16, flexWrap: "wrap" }}>
            <div>
              <label style={{ fontSize: 11, fontWeight: 700, color: "#64748b", display: "block", marginBottom: 4 }}>STEP STRATEGY</label>
              <select style={S.select} value={stepStrategy} onChange={e => setStepStrategy(e.target.value)}>
                <option value="OR">OR — try each step (fallback)</option>
                <option value="AND">AND — all steps must match</option>
              </select>
            </div>
            <div>
              <label style={{ fontSize: 11, fontWeight: 700, color: "#64748b", display: "block", marginBottom: 4 }}>VALUE MATCHING</label>
              <select style={S.select} value={valueMatching} onChange={e => setValueMatching(e.target.value)}>
                <option value="exact">Exact (case-insensitive)</option>
                <option value="fuzzy">Fuzzy ✨ (Levenshtein)</option>
              </select>
            </div>
          </div>

          <Divider />
          <div style={{ fontSize: 11, color: "#94a3b8", marginBottom: 10, fontWeight: 600 }}>STEPS (drag to reorder)</div>

          {steps.map((step, idx) => (
            <div
              key={step.id}
              style={S.stepRow}
              draggable
              onDragStart={() => onStepDragStart(idx)}
              onDragOver={e => onStepDragOver(e, idx)}
              onDrop={e => onStepDrop(e, idx)}
            >
              {/* Priority badge */}
              <div style={{ width: 24, height: 24, borderRadius: "50%", background: "#e2e8f0", display: "flex", alignItems: "center", justifyContent: "center", fontSize: 10, fontWeight: 800, color: "#64748b", flexShrink: 0, marginTop: 8 }}>
                {idx + 1}
              </div>

              <div style={S.stepBox}>
                <div style={{ display: "flex", alignItems: "center", gap: 4, flexWrap: "wrap" }}>
                  {step.fields.map((fieldKey, fi) => {
                    const cf = CANONICAL_FIELDS.find(c => c.key === fieldKey);
                    return (
                      <React.Fragment key={fieldKey}>
                        {fi > 0 && <span style={{ fontSize: 10, color: "#94a3b8", fontWeight: 700 }}>AND</span>}
                        <Pill variant="field">
                          {cf?.label || fieldKey}
                          {step.fields.length > 1 && (
                            <span onClick={() => unlinkField(step.id, fieldKey)} title="Unlink" style={{ cursor: "pointer", marginLeft: 2, opacity: 0.5 }}>⛓️</span>
                          )}
                          <span onClick={() => removeFieldFromStep(step.id, fieldKey)} style={{ cursor: "pointer", marginLeft: 2, opacity: 0.5 }}>✕</span>
                        </Pill>
                      </React.Fragment>
                    );
                  })}

                  {/* Add field to this step */}
                  {unusedFields.length > 0 && (
                    <select style={{ ...S.select, fontSize: 11, padding: "2px 6px" }}
                      value=""
                      onChange={e => { if (e.target.value) addFieldToStep(step.id, e.target.value); }}>
                      <option value="">+ Link field</option>
                      {unusedFields.map(cf => <option key={cf.key} value={cf.key}>{cf.label}</option>)}
                    </select>
                  )}
                </div>
              </div>

              {/* Reorder + remove */}
              <div style={{ display: "flex", flexDirection: "column", gap: 2 }}>
                <button style={S.btn("ghost","sm")} onClick={() => moveStep(idx, -1)} disabled={idx === 0}>▲</button>
                <button style={S.btn("ghost","sm")} onClick={() => moveStep(idx, 1)} disabled={idx === steps.length - 1}>▼</button>
              </div>
              <button style={S.btn("danger","sm")} onClick={() => removeStep(step.id)}>✕</button>
            </div>
          ))}

          {/* Unused fields → add new step */}
          {unusedFields.length > 0 && (
            <div style={{ marginTop: 10 }}>
              <span style={{ fontSize: 11, color: "#94a3b8", fontWeight: 600 }}>ADD STEP: </span>
              {unusedFields.map(cf => (
                <Pill key={cf.key} variant="default">
                  <span onClick={() => addNewStep(cf.key)} style={{ cursor: "pointer" }}>+ {cf.label}</span>
                </Pill>
              ))}
            </div>
          )}
        </div>

        {/* ── SECTION 3: Result Logic ── */}
        <div style={S.section}>
          <SectionLabel num="3">RESULT LOGIC</SectionLabel>
          <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
            {resultModeOptions.map(opt => (
              <button
                key={opt.value}
                style={{ ...S.btn(resultLogic === opt.value ? "primary" : "default"), display: "flex", flexDirection: "column", alignItems: "flex-start", padding: "10px 14px" }}
                onClick={() => setResultLogic(opt.value)}
              >
                <span style={{ fontWeight: 700 }}>{opt.label}</span>
                <span style={{ fontSize: 10, fontWeight: 400, opacity: 0.75, marginTop: 2 }}>{opt.desc}</span>
              </button>
            ))}
          </div>

          {/* Plain-english query */}
          {query && (
            <div style={{ ...S.queryBox, marginTop: 16 }}>
              <span style={{ color: "#94a3b8" }}>Query: </span>{query}
            </div>
          )}
        </div>

        {/* ── SECTION 4: Output Settings ── */}
        <div style={S.section}>
          <SectionLabel num="4">OUTPUT SETTINGS</SectionLabel>
          <div style={{ display: "flex", gap: 24, flexWrap: "wrap" }}>
            <div>
              <label style={{ fontSize: 11, fontWeight: 700, color: "#64748b", display: "block", marginBottom: 4 }}>OUTPUT FORMAT (column structure)</label>
              <select style={S.select} value={outputFileId || ""} onChange={e => setOutputFileId(Number(e.target.value))}>
                {files.map(f => (
                  <option key={f.id} value={f.id}>
                    {f.name}{f.role === "source" ? " (source)" : ""}
                  </option>
                ))}
              </select>
            </div>
            <div style={{ flex: 1, minWidth: 200 }}>
              <label style={{ fontSize: 11, fontWeight: 700, color: "#64748b", display: "block", marginBottom: 4 }}>OUTPUT FILE NAME</label>
              <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
                <input style={{ ...S.input, flex: 1 }} value={outputFileName}
                  onChange={e => setOutputFileName(e.target.value)} placeholder="Comparison_Result" />
                <span style={{ fontSize: 12, color: "#94a3b8" }}>.xlsx</span>
              </div>
              <div style={{ fontSize: 11, color: "#94a3b8", marginTop: 4 }}>
                Preview: <strong>{outputFileName || "Comparison_Result"}.xlsx</strong>
              </div>
            </div>
          </div>
        </div>

        {/* ── SECTION 5: Output Filters ── */}
        <div style={S.section}>
          <SectionLabel num="5">OUTPUT FILTERS</SectionLabel>
          <div style={{ display: "flex", gap: 10, alignItems: "center", marginBottom: filtersEnabled ? 16 : 0 }}>
            <button
              style={S.btn(filtersEnabled ? "primary" : "default")}
              onClick={() => setFiltersEnabled(v => !v)}
            >
              {filtersEnabled ? "Filters ON" : "Filters OFF"}
            </button>
            {filtersEnabled && filterGroups.length > 1 && (
              <span style={{ fontSize: 12, color: "#64748b" }}>
                Groups combined with:
                <select style={{ ...S.select, marginLeft: 6 }} value={filterGroupCombinator} onChange={e => setFilterGroupCombinator(e.target.value)}>
                  <option value="AND">AND</option>
                  <option value="OR">OR</option>
                </select>
              </span>
            )}
          </div>

          {filtersEnabled && (
            <>
              {filterGroups.map((group, gi) => (
                <div key={group.id} style={{ border: "1px solid #e2e8f0", borderRadius: 8, padding: 14, marginBottom: 10, background: "#f8fafc" }}>
                  <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 10 }}>
                    <span style={{ fontSize: 11, fontWeight: 700, color: "#64748b" }}>GROUP {gi + 1}</span>
                    <span style={{ fontSize: 11, color: "#94a3b8" }}>Within-group:</span>
                    <select style={{ ...S.select, fontSize: 11 }} value={group.combinator} onChange={e => updateGroupCombinator(group.id, e.target.value)}>
                      <option value="AND">AND</option>
                      <option value="OR">OR</option>
                    </select>
                    <button style={{ ...S.btn("ghost","sm"), marginLeft: "auto" }} onClick={() => removeFilterGroup(group.id)}>Remove group</button>
                  </div>

                  {group.filters.map(f => {
                    const ops = f.col ? getOpsForCol(f.col) : TEXT_OPS;
                    const noVal = ["is empty","is not empty"].includes(f.op);
                    return (
                      <div key={f.id} style={{ display: "flex", gap: 8, marginBottom: 6, flexWrap: "wrap", alignItems: "center" }}>
                        <select style={S.select} value={f.col} onChange={e => updateFilter(group.id, f.id, "col", e.target.value)}>
                          <option value="">Select column...</option>
                          {(outputFile?.headers || []).map(h => <option key={h} value={h}>{h}</option>)}
                        </select>
                        <select style={S.select} value={f.op} onChange={e => updateFilter(group.id, f.id, "op", e.target.value)}>
                          {ops.map(op => <option key={op} value={op}>{op}</option>)}
                        </select>
                        {!noVal && (
                          <input style={{ ...S.input, minWidth: 120 }} value={f.val}
                            onChange={e => updateFilter(group.id, f.id, "val", e.target.value)}
                            placeholder="value..." />
                        )}
                        <button style={S.btn("ghost","sm")} onClick={() => removeFilter(group.id, f.id)}>✕</button>
                      </div>
                    );
                  })}
                  <button style={S.btn("default","sm")} onClick={() => addFilter(group.id)}>+ Add filter</button>
                </div>
              ))}
              <button style={S.btn("default","sm")} onClick={addFilterGroup}>+ Add filter group</button>
            </>
          )}
        </div>

        {/* ── SECTION 6: Run ── */}
        <div style={S.section}>
          <SectionLabel num="6">RUN</SectionLabel>
          <button
            style={{ ...S.btn("primary"), fontSize: 15, padding: "12px 32px", opacity: canRun ? 1 : 0.4, cursor: canRun ? "pointer" : "not-allowed" }}
            disabled={!canRun || running}
            onClick={runComparison}
          >
            {running ? "Running..." : `Run — ${resultModeOptions.find(o => o.value === resultLogic)?.label}`}
          </button>
          {!canRun && (
            <p style={{ fontSize: 12, color: "#94a3b8", marginTop: 8 }}>
              Assign a Source file and at least one Compare file to run.
            </p>
          )}

          {/* Results */}
          {results && (
            <div style={{ marginTop: 20 }}>
              <Divider />
              <div style={{ display: "flex", alignItems: "center", gap: 10, marginBottom: 14, flexWrap: "wrap" }}>
                <span style={S.resultBadge(results.mode)}>
                  {results.matched} of {results.total} rows · {resultModeOptions.find(o => o.value === results.mode)?.label}
                </span>
                <span style={{ fontSize: 12, color: "#94a3b8" }}>{results.excluded} excluded</span>
                {results.filtersApplied && (
                  <Pill variant="compare">filters applied</Pill>
                )}
                <button
                  style={{ ...S.btn("primary","sm"), marginLeft: "auto" }}
                  onClick={downloadResult}
                >
                  ⬇ Download {outputFileName || "Comparison_Result"}.xlsx
                </button>
              </div>

              {/* Preview table */}
              {results.rows.length > 0 ? (
                <div style={{ maxHeight: 440, overflowY: "auto", border: "1px solid #e2e8f0", borderRadius: 8 }}>
                  <table style={S.table}>
                    <thead>
                      <tr>
                        {results.headers.map(h => (
                          <th key={h} style={S.th}>{h}</th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {results.rows.map((row, ri) => (
                        <tr key={ri}>
                          {results.headers.map((h, ci) => (
                            <td key={ci} style={S.td(ri % 2 === 1)}>
                              {row[ci] !== null && row[ci] !== undefined ? String(row[ci]) : ""}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              ) : (
                <p style={{ fontSize: 13, color: "#94a3b8" }}>No rows matched the selected criteria.</p>
              )}
            </div>
          )}
        </div>
      </div>
    </div>
  );
}