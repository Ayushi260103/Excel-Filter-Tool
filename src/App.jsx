import React, { useState, useMemo } from "react";
import * as XLSX from "xlsx";
import Papa from "papaparse";
import {
  useReactTable,
  getCoreRowModel,
  getSortedRowModel,
  flexRender,
} from "@tanstack/react-table";

/* ─────────────────────────────────────────────────────────────────── */
/*  Constants                                                          */
/* ─────────────────────────────────────────────────────────────────── */

const PRESETS = [
  { id: "all",     label: "All Domains" },
  { id: "expired", label: "Expired" },
  { id: "30d",     label: "≤ 30 Days" },
  { id: "90d",     label: "31 – 90 Days" },
  { id: "365d",    label: "91 – 365 Days" },
  { id: "custom",  label: "Custom Range" },
];

/* ─────────────────────────────────────────────────────────────────── */
/*  Helpers                                                            */
/* ─────────────────────────────────────────────────────────────────── */

function getDaysLeft(parsedExpiry) {
  if (!parsedExpiry || isNaN(parsedExpiry)) return NaN;
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  return Math.ceil((parsedExpiry - today) / 86400000);
}

/* ─────────────────────────────────────────────────────────────────── */
/*  Sub-components                                                     */
/* ─────────────────────────────────────────────────────────────────── */

function StatusBadge({ days }) {
  if (isNaN(days))  return <span className="text-slate-300 text-xs">—</span>;
  if (days < 0)     return <Badge color="red"    label="Expired"  />;
  if (days <= 30)   return <Badge color="orange" label="Urgent"   />;
  if (days <= 90)   return <Badge color="amber"  label="Soon"     />;
  return               <Badge color="green"  label="Active"   />;
}

const BADGE_STYLES = {
  red:    "text-red-700    bg-red-50    border-red-200",
  orange: "text-orange-700 bg-orange-50 border-orange-200",
  amber:  "text-amber-700  bg-amber-50  border-amber-200",
  green:  "text-emerald-700 bg-emerald-50 border-emerald-200",
};

function Badge({ color, label }) {
  return (
    <span className={`inline-flex items-center text-[11px] font-bold px-2.5 py-0.5 rounded-full border ${BADGE_STYLES[color]}`}>
      <span className={`w-1.5 h-1.5 rounded-full mr-1.5 ${
        color === "red" ? "bg-red-500" : color === "orange" ? "bg-orange-500" :
        color === "amber" ? "bg-amber-500" : "bg-emerald-500"
      }`} />
      {label}
    </span>
  );
}

function SortIcon({ column }) {
  const sorted = column.getIsSorted();
  return (
    <span className="inline-flex flex-col gap-[3px] ml-1">
      <svg className={`w-2 h-2 ${sorted === "asc" ? "text-violet-500" : "text-slate-300"}`} viewBox="0 0 10 6" fill="currentColor"><path d="M5 0L10 6H0L5 0Z" /></svg>
      <svg className={`w-2 h-2 ${sorted === "desc" ? "text-violet-500" : "text-slate-300"}`} viewBox="0 0 10 6" fill="currentColor"><path d="M5 6L0 0H10L5 6Z" /></svg>
    </span>
  );
}

/* ─────────────────────────────────────────────────────────────────── */
/*  Main App                                                           */
/* ─────────────────────────────────────────────────────────────────── */

export default function App() {
  const [data,        setData]        = useState([]);
  const [fileName,    setFileName]    = useState("");
  const [isDragging,  setIsDragging]  = useState(false);
  const [activePreset,setActivePreset]= useState("all");
  const [fromDate,    setFromDate]    = useState("");
  const [toDate,      setToDate]      = useState("");
  const [sorting,     setSorting]     = useState([]);
  const [loading,     setLoading]     = useState(false);

  /* ── file processing ─────────────────────────────────────────── */
  const processFile = (file) => {
    if (!file) return;
    setFileName(file.name);
    const reader = new FileReader();
    reader.onload = (evt) => {
      const wb    = XLSX.read(evt.target.result, { type: "binary" });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rows  = XLSX.utils.sheet_to_json(sheet, { raw: false });
      setData(rows.map((r) => ({
        domain:        r["DOMAIN NAME"],
        originalExpiry:r["EXPIRY DATE"],
        parsedExpiry:  new Date(r["EXPIRY DATE"]),
      })));
      setActivePreset("all");
      setFromDate(""); setToDate(""); setSorting([]);
    };
    reader.readAsBinaryString(file);
  };

  const handleFileInput = (e) => processFile(e.target.files[0]);
  const handleDrop = (e) => {
    e.preventDefault(); setIsDragging(false);
    const f = e.dataTransfer.files[0];
    if (f && (f.name.endsWith(".xlsx") || f.name.endsWith(".xls"))) processFile(f);
  };

  /* ── filtered data ───────────────────────────────────────────── */
  const filteredData = useMemo(() => {
    return data.filter((row) => {
      const d = getDaysLeft(row.parsedExpiry);
      if (isNaN(d)) return activePreset === "all";
      switch (activePreset) {
        case "expired": return d < 0;
        case "30d":     return d >= 0 && d <= 30;
        case "90d":     return d > 30 && d <= 90;
        case "365d":    return d > 90  && d <= 365;
        case "custom":
          if (fromDate && row.parsedExpiry < new Date(fromDate)) return false;
          if (toDate   && row.parsedExpiry > new Date(toDate))   return false;
          return true;
        default: return true;
      }
    });
  }, [data, activePreset, fromDate, toDate]);

  /* ── table columns ───────────────────────────────────────────── */
  const columns = useMemo(() => [
    {
      accessorKey: "domain",
      header: "Domain Name",
    },
    {
      accessorKey: "originalExpiry",
      header: "Expiry Date",
    },
    {
      id: "daysLeft",
      header: "Days Left",
      accessorFn: (row) => getDaysLeft(row.parsedExpiry),
      cell: ({ getValue }) => {
        const d = getValue();
        if (isNaN(d)) return <span className="text-slate-300">—</span>;
        if (d < 0)    return <span className="text-red-500 font-semibold">Expired</span>;
        return <span className="font-semibold text-slate-700 tabular-nums">{d}d</span>;
      },
    },
    {
      id: "status",
      header: "Status",
      enableSorting: false,
      accessorFn: (row) => getDaysLeft(row.parsedExpiry),
      cell: ({ getValue }) => <StatusBadge days={getValue()} />,
    },
  ], []);

  const table = useReactTable({
    data: filteredData,
    columns,
    state: { sorting },
    onSortingChange: setSorting,
    getCoreRowModel: getCoreRowModel(),
    getSortedRowModel: getSortedRowModel(),
  });

  /* ── CSV export ──────────────────────────────────────────────── */
  const downloadCSV = () => {
    setLoading(true);
  
    setTimeout(() => {
      const csv = Papa.unparse(
        table.getRowModel().rows.map((row) => ({
          "DOMAIN NAME": row.original.domain,
          "EXPIRY DATE": row.original.originalExpiry,
          "DAYS LEFT": getDaysLeft(row.original.parsedExpiry),
        }))
      );
  
      const a = document.createElement("a");
      a.href = URL.createObjectURL(
        new Blob([csv], { type: "text/csv;charset=utf-8;" })
      );
      a.download = "filtered_domains.csv";
      a.click();
  
      setLoading(false);
    }, 100); // small delay allows UI to render loader
  };

  const fileLoaded = data.length > 0;
  if (loading) {
    return (
      <div
        className="min-h-screen flex items-center justify-center text-slate-100"
        style={{
          background:
            "radial-gradient(ellipse at 50% 0%, #1e1b4b 0%, #020617 55%)",
        }}
      >
        <div className="flex flex-col items-center space-y-8">
  
          {/* Animated Spinner */}
          <div className="relative">
            <div className="w-20 h-20 rounded-full border-4 border-indigo-500/20"></div>
            <div className="absolute inset-0 w-20 h-20 rounded-full border-4 border-indigo-500 border-t-transparent animate-spin"></div>
          </div>
  
          {/* Loading Text */}
          <div className="text-center">
            <h2 className="text-xl font-semibold tracking-wide">
              Processing your file...
            </h2>
            <p className="text-slate-400 text-sm mt-2">
              Please wait while we parse your domains
            </p>
          </div>
  
          {/* Subtle Animated Dots */}
          <div className="flex space-x-2">
            <div className="w-2 h-2 bg-indigo-400 rounded-full animate-bounce"></div>
            <div className="w-2 h-2 bg-indigo-400 rounded-full animate-bounce delay-150"></div>
            <div className="w-2 h-2 bg-indigo-400 rounded-full animate-bounce delay-300"></div>
          </div>
  
        </div>
      </div>
    );
  }
  /* ── render ──────────────────────────────────────────────────── */
  return (
    <div className="min-h-screen bg-white relative overflow-x-hidden" style={{ fontFamily: "'Inter', system-ui, sans-serif" }}>

      {/* ── decorative background blobs ── */}
      <div className="fixed top-0 right-0 w-[700px] h-[700px] pointer-events-none"
        style={{ background: "radial-gradient(circle at 70% 30%, #ede9fe 0%, #c4b5fd30 45%, transparent 70%)", zIndex: 0 }} />
      <div className="fixed bottom-0 left-0 w-[500px] h-[500px] pointer-events-none"
        style={{ background: "radial-gradient(circle at 30% 70%, #e0e7ff40 0%, transparent 65%)", zIndex: 0 }} />

      <div className="relative" style={{ zIndex: 1 }}>

        {/* ══════════════════════ HEADER ══════════════════════════ */}
        <header className="bg-white/80 backdrop-blur-md border-b border-slate-100 sticky top-0 z-20">
          <div className="max-w-5xl mx-auto px-6 h-16 flex items-center justify-between">
            <div className="flex items-center gap-3">
              <div className="w-9 h-9 rounded-xl flex items-center justify-center"
                style={{ background: "linear-gradient(135deg, #7c3aed, #4f46e5)" }}>
                <svg className="w-4.5 h-4.5 text-white w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2.5}>
                  <path strokeLinecap="round" strokeLinejoin="round" d="M3 4a1 1 0 011-1h16a1 1 0 011 1v2a1 1 0 01-.293.707L13 13.414V19a1 1 0 01-.553.894l-4 2A1 1 0 017 21v-7.586L3.293 6.707A1 1 0 013 6V4z" />
                </svg>
              </div>
              <div>
                <span className="font-extrabold text-slate-800 text-[17px] tracking-tight leading-none block">Domain Expiry Filter</span>
                <span className="text-[11px] text-slate-400 font-medium">Excel-based domain management tool</span>
              </div>
            </div>
            <span className="hidden sm:flex items-center gap-1.5 text-xs text-slate-400 font-medium">
              <svg className="w-3.5 h-3.5 text-slate-300" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                <path strokeLinecap="round" strokeLinejoin="round" d="M12 15v2m-6 4h12a2 2 0 002-2v-6a2 2 0 00-2-2H6a2 2 0 00-2 2v6a2 2 0 002 2zm10-10V7a4 4 0 00-8 0v4h8z" />
              </svg>
              Data stays in your browser
            </span>
          </div>
        </header>

        <main className="max-w-5xl mx-auto px-6 py-10 space-y-6">

          {/* ══════════════════ UPLOAD CARD ═════════════════════ */}
          <div className="bg-white rounded-3xl border border-slate-100 shadow-sm p-8">
            <div className="mb-6">
              <h2 className="text-xl font-extrabold text-slate-800 tracking-tight">Upload your Excel file</h2>
              <p className="text-slate-400 text-sm mt-1">
                Your file should have columns named <code className="text-violet-600 font-semibold bg-violet-50 px-1.5 py-0.5 rounded">DOMAIN NAME</code> and <code className="text-violet-600 font-semibold bg-violet-50 px-1.5 py-0.5 rounded">EXPIRY DATE</code>.
              </p>
            </div>

            {/* drop zone */}
            <div
              onDrop={handleDrop}
              onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
              onDragLeave={() => setIsDragging(false)}
              className={`border-2 border-dashed rounded-2xl transition-all duration-200 ${
                isDragging
                  ? "border-violet-400 bg-violet-50"
                  : fileLoaded
                  ? "border-emerald-200 bg-emerald-50/40 hover:border-violet-300"
                  : "border-slate-200 hover:border-violet-300 hover:bg-violet-50/20"
              }`}
            >
              <div className="flex flex-col items-center justify-center py-12 px-6 text-center">

                {/* icon */}
                <div className={`w-16 h-16 rounded-2xl flex items-center justify-center mb-5 transition-all ${
                  isDragging ? "bg-violet-100 border border-violet-200" :
                  fileLoaded ? "bg-emerald-100 border border-emerald-200" :
                  "bg-slate-50 border border-slate-200"
                }`}>
                  {fileLoaded && !isDragging ? (
                    <svg className="w-8 h-8 text-emerald-500" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={1.8}>
                      <path strokeLinecap="round" strokeLinejoin="round" d="M9 12l2 2 4-4m6 2a9 9 0 11-18 0 9 9 0 0118 0z" />
                    </svg>
                  ) : (
                    <svg className={`w-8 h-8 transition-colors ${isDragging ? "text-violet-500" : "text-violet-400"}`} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={1.5}>
                      <path strokeLinecap="round" strokeLinejoin="round" d="M19.5 14.25v-2.625a3.375 3.375 0 00-3.375-3.375h-1.5A1.125 1.125 0 0113.5 7.125v-1.5a3.375 3.375 0 00-3.375-3.375H8.25m6.75 12l-3-3m0 0l-3 3m3-3v6m-1.5-15H5.625c-.621 0-1.125.504-1.125 1.125v17.25c0 .621.504 1.125 1.125 1.125h12.75c.621 0 1.125-.504 1.125-1.125V11.25a9 9 0 00-9-9z" />
                    </svg>
                  )}
                </div>

                {fileLoaded && !isDragging ? (
                  /* ── loaded state ── */
                  <div className="flex flex-col items-center gap-3">
                    <div className="flex items-center gap-2 bg-emerald-50 border border-emerald-200 text-emerald-700 text-sm font-semibold px-4 py-2 rounded-full">
                      <svg className="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2.5}>
                        <path strokeLinecap="round" strokeLinejoin="round" d="M5 13l4 4L19 7" />
                      </svg>
                      {fileName}
                      <span className="font-normal text-emerald-500">— {data.length.toLocaleString()} domains</span>
                    </div>
                    <label className="cursor-pointer text-sm text-violet-600 hover:text-violet-700 font-semibold underline underline-offset-2 transition-colors">
                      Upload a different file
                      <input type="file" accept=".xlsx,.xls" onChange={handleFileInput} className="hidden" />
                    </label>
                  </div>
                ) : (
                  /* ── empty / dragging state ── */
                  <>
                    <p className="text-slate-600 text-sm leading-relaxed">
                      <label className="cursor-pointer text-violet-600 font-bold hover:text-violet-700 transition-colors">
                        Click here
                        <input type="file" accept=".xlsx,.xls" onChange={handleFileInput} className="hidden" />
                      </label>
                      {" "}to upload your file or drag and drop.
                    </p>
                    <p className="text-slate-400 text-xs mt-2 font-medium">Supported Format: .xlsx, .xls</p>
                  </>
                )}
              </div>
            </div>
          </div>

          {/* ══════════════════ FILTER + TABLE ══════════════════ */}
          {fileLoaded && (
            <>
              {/* ── FILTER CARD ── */}
              <div className="bg-white rounded-3xl border border-slate-100 shadow-sm p-6">

                {/* top row: title + live count */}
                <div className="flex items-start justify-between mb-5 gap-4">
                  <div>
                    <h3 className="text-lg font-extrabold text-slate-800 tracking-tight">Filter by Expiry</h3>
                    <p className="text-slate-400 text-sm mt-0.5">Choose a time range to narrow down domains.</p>
                  </div>
                  <div className="flex-shrink-0 text-right">
                    <p className="text-2xl font-extrabold text-violet-600 leading-none tabular-nums">{filteredData.length.toLocaleString()}</p>
                    <p className="text-xs text-slate-400 font-medium mt-0.5">of {data.length.toLocaleString()} shown</p>
                  </div>
                </div>

                {/* preset buttons */}
                <div className="flex flex-wrap gap-2">
                  {PRESETS.map((p) => {
                    const isActive = activePreset === p.id;
                    return (
                      <button
                        key={p.id}
                        onClick={() => setActivePreset(p.id)}
                        className={`px-4 py-2 rounded-xl text-sm font-semibold border transition-all duration-150 ${
                          isActive
                            ? "text-white border-transparent"
                            : "bg-white text-slate-600 border-slate-200 hover:border-violet-300 hover:text-violet-700 hover:bg-violet-50"
                        }`}
                        style={isActive ? {
                          background: "linear-gradient(135deg, #7c3aed, #4f46e5)",
                          boxShadow: "0 4px 14px rgba(124,58,237,0.30)",
                        } : {}}
                      >
                        {p.label}
                      </button>
                    );
                  })}
                </div>

                {/* custom date pickers */}
                {activePreset === "custom" && (
                  <div className="mt-5 pt-5 border-t border-slate-100 flex flex-col sm:flex-row gap-4 items-end">
                    <div className="flex-1">
                      <label className="block text-[11px] font-bold text-slate-400 uppercase tracking-widest mb-2">From Date</label>
                      <input
                        type="date"
                        value={fromDate}
                        onChange={(e) => setFromDate(e.target.value)}
                        className="w-full border border-slate-200 rounded-xl px-4 py-2.5 text-sm text-slate-700 bg-slate-50 focus:outline-none focus:ring-2 focus:ring-violet-400 focus:border-violet-400 transition"
                      />
                    </div>
                    <div className="hidden sm:flex items-center pb-3 text-slate-300">
                      <svg className="w-5 h-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                        <path strokeLinecap="round" strokeLinejoin="round" d="M17 8l4 4m0 0l-4 4m4-4H3" />
                      </svg>
                    </div>
                    <div className="flex-1">
                      <label className="block text-[11px] font-bold text-slate-400 uppercase tracking-widest mb-2">To Date</label>
                      <input
                        type="date"
                        value={toDate}
                        onChange={(e) => setToDate(e.target.value)}
                        className="w-full border border-slate-200 rounded-xl px-4 py-2.5 text-sm text-slate-700 bg-slate-50 focus:outline-none focus:ring-2 focus:ring-violet-400 focus:border-violet-400 transition"
                      />
                    </div>
                  </div>
                )}
              </div>

              {/* ── RESULTS TABLE ── */}
              <div className="bg-white rounded-3xl border border-slate-100 shadow-sm overflow-hidden">

                {/* table toolbar */}
                <div className="px-6 py-4 border-b border-slate-100 flex items-center justify-between gap-3">
                  <div className="flex items-center gap-3">
                    <h3 className="text-base font-extrabold text-slate-800 tracking-tight">Domain List</h3>
                    <span className="text-xs font-bold text-violet-600 bg-violet-50 border border-violet-100 px-2.5 py-0.5 rounded-full">
                      {filteredData.length.toLocaleString()} {filteredData.length === 1 ? "entry" : "entries"}
                    </span>
                  </div>
                  {filteredData.length > 0 && (
                    <button
                      onClick={downloadCSV}
                      disabled={loading}
                      className="flex items-center gap-2 text-sm font-bold text-white px-5 py-2.5 rounded-xl transition-all active:scale-95"
                      style={{
                        background: "linear-gradient(135deg, #7c3aed, #4f46e5)",
                        boxShadow: "0 4px 14px rgba(124,58,237,0.28)",
                      }}
                    >
                      <svg className="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                        <path strokeLinecap="round" strokeLinejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1M16 12l-4 4m0 0l-4-4m4 4V4" />
                      </svg>
                      Export CSV
                    </button>
                  )}
                </div>

                {filteredData.length === 0 ? (
                  /* empty state */
                  <div className="flex flex-col items-center justify-center py-20 text-center px-6">
                    <div className="w-14 h-14 rounded-2xl bg-amber-50 border border-amber-100 flex items-center justify-center mb-4">
                      <svg className="w-7 h-7 text-amber-400" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={1.5}>
                        <path strokeLinecap="round" strokeLinejoin="round" d="M12 9v3.75m9-.75a9 9 0 11-18 0 9 9 0 0118 0zm-9 3.75h.008v.008H12v-.008z" />
                      </svg>
                    </div>
                    <p className="text-slate-700 font-bold text-base">No domains match this filter</p>
                    <p className="text-slate-400 text-sm mt-1">Try selecting a different time range.</p>
                  </div>
                ) : (
                  <div className="overflow-auto max-h-[62vh] scrollbar-thin">
                    <table className="w-full text-sm">
                      <thead className="sticky top-0 z-10">
                        {table.getHeaderGroups().map((hg) => (
                          <tr key={hg.id}>
                            <th className="w-12 px-5 py-4 text-left text-[11px] font-bold text-slate-400 uppercase tracking-widest bg-slate-50 border-b border-slate-100">
                              #
                            </th>
                            {hg.headers.map((h) => (
                              <th
                                key={h.id}
                                onClick={h.column.getToggleSortingHandler()}
                                className="px-5 py-4 text-left text-[11px] font-bold text-slate-500 uppercase tracking-widest bg-slate-50 border-b border-slate-100 cursor-pointer select-none hover:text-violet-600 hover:bg-violet-50/60 transition-colors whitespace-nowrap"
                              >
                                <span className="inline-flex items-center gap-1">
                                  {flexRender(h.column.columnDef.header, h.getContext())}
                                  {h.column.getCanSort() && <SortIcon column={h.column} />}
                                </span>
                              </th>
                            ))}
                          </tr>
                        ))}
                      </thead>
                      <tbody>
                        {table.getRowModel().rows.map((row, idx) => (
                          <tr
                            key={row.id}
                            className={`border-b border-slate-50 transition-colors hover:bg-violet-50/40 ${
                              idx % 2 === 0 ? "bg-white" : "bg-slate-50/50"
                            }`}
                          >
                            <td className="px-5 py-3.5 text-slate-300 text-xs font-medium tabular-nums">
                              {idx + 1}
                            </td>
                            {row.getVisibleCells().map((cell, ci) => (
                              <td
                                key={cell.id}
                                className={`px-5 py-3.5 ${
                                  ci === 0
                                    ? "text-slate-800 font-semibold"
                                    : ci === 1
                                    ? "text-slate-500 font-mono text-xs tracking-wide"
                                    : "text-slate-700"
                                }`}
                              >
                                {flexRender(cell.column.columnDef.cell, cell.getContext())}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}

                {/* table footer */}
                {filteredData.length > 0 && (
                  <div className="px-6 py-3 border-t border-slate-100 flex items-center justify-between">
                    <p className="text-xs text-slate-400 font-medium">
                      {filteredData.length.toLocaleString()} {filteredData.length === 1 ? "domain" : "domains"} · click column headers to sort
                    </p>
                    <div className="flex items-center gap-3 text-xs font-semibold">
                      <span className="flex items-center gap-1 text-red-500"><span className="w-2 h-2 rounded-full bg-red-400" />Expired</span>
                      <span className="flex items-center gap-1 text-orange-500"><span className="w-2 h-2 rounded-full bg-orange-400" />Urgent ≤30d</span>
                      <span className="flex items-center gap-1 text-amber-600"><span className="w-2 h-2 rounded-full bg-amber-400" />Soon ≤90d</span>
                      <span className="flex items-center gap-1 text-emerald-600"><span className="w-2 h-2 rounded-full bg-emerald-400" />Active</span>
                    </div>
                  </div>
                )}
              </div>
            </>
          )}
        </main>

        {/* ══════════════════════ FOOTER ══════════════════════════ */}
        <footer className="max-w-5xl mx-auto px-6 pb-8 text-center">
          <p className="text-xs text-slate-300 font-medium">
            Your data never leaves your browser — no servers, no uploads.
          </p>
        </footer>

      </div>
    </div>
  );
}
