"use client";

import React, { useCallback, useEffect, useMemo, useState } from "react";
import * as XLSX from "xlsx";

interface OrderRecord {
  FY: string;
  Factory: string;
  PONo: string;
  PINo: string;
  OrderRef: string;
  SKU: string;
  OrderType: string;
  QTY: number;
  Price: number;
  InvoiceValue: number;
  OrderDate: string;
  CommittedQC: string;
  Warehouse: string;
  Mode: string;
  Forwarder: string;
  Status: string;
  GRN: string;
  WHFacility: string;
}

interface DashboardPayload {
  kpis: {
    totalRows: number;
    totalQty: number;
    totalInvoiceValue: number;
  };
  byFactory: Record<string, { qty: number; value: number; orders: number }>;
  byOrderType: Record<string, { qty: number; value: number; orders: number }>;
  orders: OrderRecord[];
}

type ColumnKey = keyof OrderRecord;

const COLUMN_DEFS: Array<{ key: ColumnKey; label: string; align?: "right" | "left" }> = [
  { key: "FY", label: "FY" },
  { key: "Factory", label: "Factory" },
  { key: "PONo", label: "PO No" },
  { key: "PINo", label: "PI No" },
  { key: "SKU", label: "SKU" },
  { key: "OrderType", label: "Order Type" },
  { key: "QTY", label: "QTY", align: "right" },
  { key: "Price", label: "Price ($)", align: "right" },
  { key: "InvoiceValue", label: "Invoice Value ($)", align: "right" },
  { key: "OrderDate", label: "Order Date" },
  { key: "CommittedQC", label: "Committed QC" },
  { key: "Warehouse", label: "Warehouse" },
  { key: "Mode", label: "Mode" },
  { key: "Forwarder", label: "Forwarder" },
  { key: "Status", label: "Miraggio Status" },
  { key: "GRN", label: "GRN Status" },
  { key: "WHFacility", label: "WH Facility" },
];

const DEFAULT_VISIBLE_COLUMNS: ColumnKey[] = [
  "FY",
  "Factory",
  "PONo",
  "PINo",
  "SKU",
  "OrderType",
  "QTY",
  "Price",
  "InvoiceValue",
  "OrderDate",
  "Status",
  "GRN",
];

export default function ChinaOrderDashboard() {
  const [data, setData] = useState<DashboardPayload | null>(null);
  const [loading, setLoading] = useState(true);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [copiedMsg, setCopiedMsg] = useState<string | null>(null);

  // Filters & search
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedFY, setSelectedFY] = useState("ALL");
  const [selectedFactory, setSelectedFactory] = useState("ALL");
  const [selectedOrderType, setSelectedOrderType] = useState("ALL");
  const [selectedStatus, setSelectedStatus] = useState("ALL");
  const [minQty, setMinQty] = useState("");
  const [maxQty, setMaxQty] = useState("");
  const [dateFrom, setDateFrom] = useState("");
  const [dateTo, setDateTo] = useState("");

  // Table controls
  const [pageSize, setPageSize] = useState<number>(25);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [sortKey, setSortKey] = useState<ColumnKey | null>(null);
  const [sortDir, setSortDir] = useState<"asc" | "desc">("desc");
  const [visibleCols, setVisibleCols] = useState<ColumnKey[]>(DEFAULT_VISIBLE_COLUMNS);
  const [showColPicker, setShowColPicker] = useState(false);

  const fetchDashboard = useCallback(async () => {
    try {
      setLoading(true);
      setErrorMsg(null);
      const res = await fetch("/api/dashboard", { cache: "no-store" });
      const json = await res.json();
      if (!res.ok) {
        setErrorMsg(json.error || "Failed to load workbook data");
      } else {
        setData(json);
      }
    } catch {
      setErrorMsg("Unable to reach dashboard API.");
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    fetchDashboard();
  }, [fetchDashboard]);

  const filterOptions = useMemo(() => {
    const orders = data?.orders ?? [];
    const unique = (arr: string[]) =>
      Array.from(new Set(arr.filter((v) => v && v !== "-" && v !== "Unassigned" && v !== "Unspecified"))).sort();
    return {
      fys: unique(orders.map((o) => o.FY)),
      factories: unique(orders.map((o) => o.Factory)),
      orderTypes: unique(orders.map((o) => o.OrderType)),
      statuses: unique(orders.map((o) => o.Status)),
    };
  }, [data]);

  const filteredOrders = useMemo(() => {
    const list = data?.orders ?? [];
    const q = searchQuery.trim().toLowerCase();
    const minQ = minQty !== "" ? Number(minQty) : null;
    const maxQ = maxQty !== "" ? Number(maxQty) : null;

    const result = list.filter((row) => {
      if (selectedFY !== "ALL" && row.FY !== selectedFY) return false;
      if (selectedFactory !== "ALL" && row.Factory !== selectedFactory) return false;
      if (selectedOrderType !== "ALL" && row.OrderType !== selectedOrderType) return false;
      if (selectedStatus !== "ALL" && row.Status !== selectedStatus) return false;
      if (minQ !== null && !Number.isNaN(minQ) && row.QTY < minQ) return false;
      if (maxQ !== null && !Number.isNaN(maxQ) && row.QTY > maxQ) return false;

      if (dateFrom && row.OrderDate && row.OrderDate < dateFrom) return false;
      if (dateTo && row.OrderDate && row.OrderDate > dateTo) return false;

      if (q) {
        const haystack = [
          row.FY,
          row.Factory,
          row.PONo,
          row.PINo,
          row.OrderRef,
          row.SKU,
          row.OrderType,
          row.Status,
          row.GRN,
          row.Warehouse,
          row.Forwarder,
        ]
          .join(" ")
          .toLowerCase();
        if (!haystack.includes(q)) return false;
      }
      return true;
    });

    if (!sortKey) return result;

    return [...result].sort((a, b) => {
      const av = a[sortKey];
      const bv = b[sortKey];
      if (typeof av === "number" && typeof bv === "number") {
        return sortDir === "asc" ? av - bv : bv - av;
      }
      return sortDir === "asc"
        ? String(av).localeCompare(String(bv))
        : String(bv).localeCompare(String(av));
    });
  }, [
    data,
    searchQuery,
    selectedFY,
    selectedFactory,
    selectedOrderType,
    selectedStatus,
    minQty,
    maxQty,
    dateFrom,
    dateTo,
    sortKey,
    sortDir,
  ]);

  useEffect(() => {
    setCurrentPage(1);
  }, [
    searchQuery,
    selectedFY,
    selectedFactory,
    selectedOrderType,
    selectedStatus,
    minQty,
    maxQty,
    dateFrom,
    dateTo,
    pageSize,
  ]);

  const filteredSummary = useMemo(() => {
    let qty = 0;
    let val = 0;
    for (const r of filteredOrders) {
      qty += r.QTY || 0;
      val += r.InvoiceValue || 0;
    }
    return { count: filteredOrders.length, qty, val };
  }, [filteredOrders]);

  const totalPages = Math.max(1, Math.ceil(filteredOrders.length / pageSize));
  const paginatedOrders = useMemo(() => {
    const start = (currentPage - 1) * pageSize;
    return filteredOrders.slice(start, start + pageSize);
  }, [filteredOrders, currentPage, pageSize]);

  const handleSort = (key: ColumnKey) => {
    if (sortKey === key) {
      setSortDir((d) => (d === "asc" ? "desc" : "asc"));
    } else {
      setSortKey(key);
      setSortDir("asc");
    }
  };

  const toggleColumn = (key: ColumnKey) => {
    setVisibleCols((prev) => {
      if (prev.includes(key)) {
        return prev.length > 1 ? prev.filter((k) => k !== key) : prev;
      }
      return COLUMN_DEFS.map((c) => c.key).filter((k) => prev.includes(k) || k === key);
    });
  };

  const resetFilters = () => {
    setSearchQuery("");
    setSelectedFY("ALL");
    setSelectedFactory("ALL");
    setSelectedOrderType("ALL");
    setSelectedStatus("ALL");
    setMinQty("");
    setMaxQty("");
    setDateFrom("");
    setDateTo("");
    setSortKey(null);
  };

  const exportRows = filteredOrders.map((r) => {
    const obj: Record<string, string | number> = {};
    for (const colKey of visibleCols) {
      const def = COLUMN_DEFS.find((c) => c.key === colKey);
      obj[def?.label || colKey] = r[colKey];
    }
    return obj;
  });

  const handleExportCSV = () => {
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const csv = XLSX.utils.sheet_to_csv(ws);
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `China_Orders_Filtered_${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleExportExcel = () => {
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Filtered_Orders");
    XLSX.writeFile(wb, `China_Orders_Filtered_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const handleCopyRows = async () => {
    if (exportRows.length === 0) return;
    const headersLine = Object.keys(exportRows[0]).join("\t");
    const bodyLines = exportRows.map((row) => Object.values(row).join("\t"));
    await navigator.clipboard.writeText([headersLine, ...bodyLines].join("\n"));
    setCopiedMsg(`Copied ${exportRows.length} rows to clipboard`);
    setTimeout(() => setCopiedMsg(null), 2500);
  };

  return (
    <div style={{ minHeight: "100vh", background: "#f1f5f9", color: "#0f172a" }}>
      {/* Top Portal Banner */}
      <header
        style={{
          background: "linear-gradient(90deg, #0f172a 0%, #1e3a5f 100%)",
          color: "#ffffff",
          padding: "18px 28px",
          borderBottom: "3px solid #0ea5e9",
        }}
      >
        <div
          style={{
            maxWidth: "1440px",
            margin: "0 auto",
            display: "flex",
            justifyContent: "space-between",
            alignItems: "center",
            flexWrap: "wrap",
            gap: "12px",
          }}
        >
          <div>
            <div style={{ display: "flex", alignItems: "center", gap: "10px" }}>
              <h1 style={{ margin: 0, fontSize: "22px", fontWeight: 700, letterSpacing: "-0.01em" }}>
                China Order Master Explorer
              </h1>
              <span
                style={{
                  fontSize: "11px",
                  fontWeight: 700,
                  background: "rgba(14, 165, 233, 0.22)",
                  color: "#7dd3fc",
                  border: "1px solid rgba(125, 211, 252, 0.4)",
                  padding: "3px 8px",
                  borderRadius: "999px",
                  textTransform: "uppercase",
                }}
              >
                Live Read-Only Sync
              </span>
            </div>
            <p style={{ margin: "4px 0 0", fontSize: "13px", color: "#cbd5e1" }}>
              Connected to SharePoint Workbook • Tab: <strong>Main Sheet</strong> • Search, Filter & Export Live Records
            </p>
          </div>

          <div style={{ display: "flex", alignItems: "center", gap: "10px" }}>
            {copiedMsg && (
              <span
                style={{
                  background: "#059669",
                  color: "#fff",
                  padding: "6px 12px",
                  borderRadius: "6px",
                  fontSize: "12px",
                  fontWeight: 600,
                }}
              >
                {copiedMsg}
              </span>
            )}
            <button
              onClick={fetchDashboard}
              disabled={loading}
              style={{
                padding: "9px 16px",
                borderRadius: "7px",
                border: "1px solid rgba(255,255,255,0.22)",
                background: "#0284c7",
                color: "#ffffff",
                fontWeight: 600,
                fontSize: "13px",
                cursor: "pointer",
              }}
            >
              {loading ? "Syncing..." : "Sync Live Sheet"}
            </button>
          </div>
        </div>
      </header>

      <main style={{ maxWidth: "1440px", margin: "0 auto", padding: "22px 28px" }}>
        {errorMsg && (
          <div
            style={{
              background: "#fef2f2",
              border: "1px solid #fecaca",
              color: "#991b1b",
              padding: "12px 16px",
              borderRadius: "8px",
              marginBottom: "18px",
              fontSize: "13px",
            }}
          >
            <strong>Read Notice:</strong> {errorMsg}
          </div>
        )}

        {/* KPI Strip */}
        <div
          style={{
            display: "grid",
            gridTemplateColumns: "repeat(auto-fit, minmax(220px, 1fr))",
            gap: "14px",
            marginBottom: "20px",
          }}
        >
          <div style={{ background: "#fff", borderRadius: "10px", padding: "16px 18px", border: "1px solid #e2e8f0" }}>
            <div style={{ fontSize: "11px", fontWeight: 700, color: "#64748b", textTransform: "uppercase" }}>
              Master Sheet Line Items
            </div>
            <div style={{ fontSize: "26px", fontWeight: 800, marginTop: "6px" }}>
              {loading ? "..." : (data?.kpis.totalRows ?? 0).toLocaleString()}
            </div>
            <div style={{ fontSize: "12px", color: "#475569", marginTop: "4px" }}>
              Showing <strong>{filteredSummary.count.toLocaleString()}</strong> matching filter
            </div>
          </div>

          <div style={{ background: "#fff", borderRadius: "10px", padding: "16px 18px", border: "1px solid #e2e8f0" }}>
            <div style={{ fontSize: "11px", fontWeight: 700, color: "#64748b", textTransform: "uppercase" }}>
              Filtered Order QTY
            </div>
            <div style={{ fontSize: "26px", fontWeight: 800, marginTop: "6px", color: "#0369a1" }}>
              {loading ? "..." : filteredSummary.qty.toLocaleString()}
            </div>
            <div style={{ fontSize: "12px", color: "#475569", marginTop: "4px" }}>
              Total Sheet QTY: {(data?.kpis.totalQty ?? 0).toLocaleString()}
            </div>
          </div>

          <div style={{ background: "#fff", borderRadius: "10px", padding: "16px 18px", border: "1px solid #e2e8f0" }}>
            <div style={{ fontSize: "11px", fontWeight: 700, color: "#64748b", textTransform: "uppercase" }}>
              Filtered Invoice Value
            </div>
            <div style={{ fontSize: "26px", fontWeight: 800, marginTop: "6px", color: "#047857" }}>
              {loading
                ? "..."
                : `$${filteredSummary.val.toLocaleString(undefined, {
                    minimumFractionDigits: 2,
                    maximumFractionDigits: 2,
                  })}`}
            </div>
            <div style={{ fontSize: "12px", color: "#475569", marginTop: "4px" }}>
              Total Sheet Value: $
              {(data?.kpis.totalInvoiceValue ?? 0).toLocaleString(undefined, {
                minimumFractionDigits: 2,
                maximumFractionDigits: 2,
              })}
            </div>
          </div>

          <div style={{ background: "#fff", borderRadius: "10px", padding: "16px 18px", border: "1px solid #e2e8f0" }}>
            <div style={{ fontSize: "11px", fontWeight: 700, color: "#64748b", textTransform: "uppercase" }}>
              Active Factories
            </div>
            <div style={{ fontSize: "26px", fontWeight: 800, marginTop: "6px" }}>
              {loading ? "..." : filterOptions.factories.length}
            </div>
            <div style={{ fontSize: "12px", color: "#475569", marginTop: "4px" }}>
              Click any factory below to filter
            </div>
          </div>
        </div>

        {/* Interactive Factory Quick-Filter Pills */}
        {data && Object.keys(data.byFactory).length > 0 && (
          <div
            style={{
              background: "#fff",
              borderRadius: "10px",
              padding: "14px 18px",
              border: "1px solid #e2e8f0",
              marginBottom: "20px",
            }}
          >
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "10px" }}>
              <span style={{ fontSize: "12px", fontWeight: 700, color: "#334155", textTransform: "uppercase" }}>
                Factory Overview (Click to Filter)
              </span>
              {selectedFactory !== "ALL" && (
                <button
                  onClick={() => setSelectedFactory("ALL")}
                  style={{
                    border: "none",
                    background: "transparent",
                    color: "#0284c7",
                    fontSize: "12px",
                    fontWeight: 600,
                    cursor: "pointer",
                  }}
                >
                  Clear Factory ({selectedFactory})
                </button>
              )}
            </div>
            <div style={{ display: "flex", flexWrap: "wrap", gap: "8px" }}>
              {Object.entries(data.byFactory)
                .sort((a, b) => b[1].value - a[1].value)
                .map(([factory, stats]) => {
                  const active = selectedFactory === factory;
                  return (
                    <button
                      key={factory}
                      onClick={() => setSelectedFactory(active ? "ALL" : factory)}
                      style={{
                        padding: "7px 12px",
                        borderRadius: "8px",
                        border: active ? "1.5px solid #0284c7" : "1px solid #cbd5e1",
                        background: active ? "#e0f2fe" : "#f8fafc",
                        color: active ? "#0369a1" : "#0f172a",
                        cursor: "pointer",
                        fontSize: "12px",
                        display: "flex",
                        alignItems: "center",
                        gap: "8px",
                        fontWeight: active ? 700 : 600,
                      }}
                    >
                      <span>{factory}</span>
                      <span style={{ color: "#64748b", fontWeight: 500 }}>
                        {stats.qty.toLocaleString()} qty • $
                        {Math.round(stats.value).toLocaleString()}
                      </span>
                    </button>
                  );
                })}
            </div>
          </div>
        )}

        {/* Filter Panel (Inspired by Reference Data Explorer) */}
        <section
          style={{
            background: "#fff",
            borderRadius: "10px",
            padding: "18px",
            border: "1px solid #e2e8f0",
            marginBottom: "20px",
          }}
        >
          <div
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(auto-fit, minmax(190px, 1fr))",
              gap: "12px",
              marginBottom: "12px",
            }}
          >
            <div>
              <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569", marginBottom: "4px" }}>
                GLOBAL SEARCH
              </label>
              <input
                type="text"
                placeholder="Search SKU, PO, PI, Factory..."
                value={searchQuery}
                onChange={(e) => setSearchQuery(e.target.value)}
                style={{
                  width: "100%",
                  padding: "8px 10px",
                  borderRadius: "7px",
                  border: "1px solid #cbd5e1",
                  fontSize: "13px",
                  boxSizing: "border-box",
                }}
              />
            </div>

            <div>
              <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569", marginBottom: "4px" }}>
                FINANCIAL YEAR (FY)
              </label>
              <select
                value={selectedFY}
                onChange={(e) => setSelectedFY(e.target.value)}
                style={{ width: "100%", padding: "8px 10px", borderRadius: "7px", border: "1px solid #cbd5e1", fontSize: "13px", background: "#fff" }}
              >
                <option value="ALL">All FYs</option>
                {filterOptions.fys.map((fy) => (
                  <option key={fy} value={fy}>
                    {fy}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569", marginBottom: "4px" }}>
                FACTORY
              </label>
              <select
                value={selectedFactory}
                onChange={(e) => setSelectedFactory(e.target.value)}
                style={{ width: "100%", padding: "8px 10px", borderRadius: "7px", border: "1px solid #cbd5e1", fontSize: "13px", background: "#fff" }}
              >
                <option value="ALL">All Factories</option>
                {filterOptions.factories.map((f) => (
                  <option key={f} value={f}>
                    {f}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569", marginBottom: "4px" }}>
                ORDER TYPE
              </label>
              <select
                value={selectedOrderType}
                onChange={(e) => setSelectedOrderType(e.target.value)}
                style={{ width: "100%", padding: "8px 10px", borderRadius: "7px", border: "1px solid #cbd5e1", fontSize: "13px", background: "#fff" }}
              >
                <option value="ALL">All Order Types</option>
                {filterOptions.orderTypes.map((t) => (
                  <option key={t} value={t}>
                    {t}
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569", marginBottom: "4px" }}>
                MIRAGGIO STATUS
              </label>
              <select
                value={selectedStatus}
                onChange={(e) => setSelectedStatus(e.target.value)}
                style={{ width: "100%", padding: "8px 10px", borderRadius: "7px", border: "1px solid #cbd5e1", fontSize: "13px", background: "#fff" }}
              >
                <option value="ALL">All Statuses</option>
                {filterOptions.statuses.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
            </div>
          </div>

          {/* Secondary Filter Row: QTY Range & Order Date Range */}
          <div
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(auto-fit, minmax(160px, 1fr))",
              gap: "12px",
              alignItems: "end",
            }}
          >
            <div>
              <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569", marginBottom: "4px" }}>
                MIN QTY
              </label>
              <input
                type="number"
                placeholder="0"
                value={minQty}
                onChange={(e) => setMinQty(e.target.value)}
                style={{ width: "100%", padding: "7px 10px", borderRadius: "7px", border: "1px solid #cbd5e1", fontSize: "13px", boxSizing: "border-box" }}
              />
            </div>
            <div>
              <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569", marginBottom: "4px" }}>
                MAX QTY
              </label>
              <input
                type="number"
                placeholder="Any"
                value={maxQty}
                onChange={(e) => setMaxQty(e.target.value)}
                style={{ width: "100%", padding: "7px 10px", borderRadius: "7px", border: "1px solid #cbd5e1", fontSize: "13px", boxSizing: "border-box" }}
              />
            </div>
            <div>
              <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569", marginBottom: "4px" }}>
                ORDER DATE FROM
              </label>
              <input
                type="date"
                value={dateFrom}
                onChange={(e) => setDateFrom(e.target.value)}
                style={{ width: "100%", padding: "7px 10px", borderRadius: "7px", border: "1px solid #cbd5e1", fontSize: "13px", boxSizing: "border-box" }}
              />
            </div>
            <div>
              <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569", marginBottom: "4px" }}>
                ORDER DATE UPTO
              </label>
              <input
                type="date"
                value={dateTo}
                onChange={(e) => setDateTo(e.target.value)}
                style={{ width: "100%", padding: "7px 10px", borderRadius: "7px", border: "1px solid #cbd5e1", fontSize: "13px", boxSizing: "border-box" }}
              />
            </div>
            <div>
              <button
                onClick={resetFilters}
                style={{
                  width: "100%",
                  padding: "8px 12px",
                  borderRadius: "7px",
                  border: "1px solid #cbd5e1",
                  background: "#f8fafc",
                  color: "#334155",
                  fontWeight: 600,
                  fontSize: "13px",
                  cursor: "pointer",
                }}
              >
                Reset All Filters
              </button>
            </div>
          </div>
        </section>

        {/* Table Toolbar: Show Entries, Column Selector, Copy, CSV, Excel */}
        <section
          style={{
            background: "#fff",
            borderRadius: "10px",
            border: "1px solid #e2e8f0",
            overflow: "hidden",
          }}
        >
          <div
            style={{
              padding: "14px 18px",
              borderBottom: "1px solid #e2e8f0",
              display: "flex",
              justifyContent: "space-between",
              alignItems: "center",
              flexWrap: "wrap",
              gap: "12px",
            }}
          >
            <div style={{ display: "flex", alignItems: "center", gap: "14px", flexWrap: "wrap" }}>
              <div style={{ display: "flex", alignItems: "center", gap: "6px", fontSize: "13px" }}>
                <span>Show</span>
                <select
                  value={pageSize}
                  onChange={(e) => setPageSize(Number(e.target.value))}
                  style={{
                    padding: "5px 8px",
                    borderRadius: "6px",
                    border: "1px solid #cbd5e1",
                    background: "#fff",
                    fontWeight: 600,
                  }}
                >
                  <option value={10}>10</option>
                  <option value={25}>25</option>
                  <option value={50}>50</option>
                  <option value={100}>100</option>
                </select>
                <span>entries</span>
              </div>

              <div style={{ position: "relative" }}>
                <button
                  onClick={() => setShowColPicker((s) => !s)}
                  style={{
                    padding: "6px 12px",
                    borderRadius: "6px",
                    border: "1px solid #0f766e",
                    background: "#0f766e",
                    color: "#fff",
                    fontWeight: 600,
                    fontSize: "12px",
                    cursor: "pointer",
                  }}
                >
                  Select Columns ({visibleCols.length})
                </button>

                {showColPicker && (
                  <div
                    style={{
                      position: "absolute",
                      top: "36px",
                      left: 0,
                      zIndex: 30,
                      background: "#fff",
                      border: "1px solid #cbd5e1",
                      borderRadius: "8px",
                      padding: "10px 12px",
                      boxShadow: "0 10px 25px rgba(0,0,0,0.12)",
                      width: "220px",
                      maxHeight: "280px",
                      overflowY: "auto",
                    }}
                  >
                    {COLUMN_DEFS.map((col) => (
                      <label
                        key={col.key}
                        style={{
                          display: "flex",
                          alignItems: "center",
                          gap: "8px",
                          padding: "4px 0",
                          fontSize: "12px",
                          cursor: "pointer",
                        }}
                      >
                        <input
                          type="checkbox"
                          checked={visibleCols.includes(col.key)}
                          onChange={() => toggleColumn(col.key)}
                        />
                        <span>{col.label}</span>
                      </label>
                    ))}
                  </div>
                )}
              </div>
            </div>

            <div style={{ display: "flex", alignItems: "center", gap: "8px" }}>
              <button
                onClick={handleCopyRows}
                style={{
                  padding: "6px 12px",
                  borderRadius: "6px",
                  border: "1px solid #cbd5e1",
                  background: "#f8fafc",
                  color: "#0f172a",
                  fontWeight: 600,
                  fontSize: "12px",
                  cursor: "pointer",
                }}
              >
                Copy
              </button>
              <button
                onClick={handleExportCSV}
                style={{
                  padding: "6px 12px",
                  borderRadius: "6px",
                  border: "1px solid #cbd5e1",
                  background: "#f8fafc",
                  color: "#0f172a",
                  fontWeight: 600,
                  fontSize: "12px",
                  cursor: "pointer",
                }}
              >
                CSV
              </button>
              <button
                onClick={handleExportExcel}
                style={{
                  padding: "6px 12px",
                  borderRadius: "6px",
                  border: "1px solid #cbd5e1",
                  background: "#f8fafc",
                  color: "#0f172a",
                  fontWeight: 600,
                  fontSize: "12px",
                  cursor: "pointer",
                }}
              >
                Excel (.xlsx)
              </button>
            </div>
          </div>

          {/* Data Table */}
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "13px", textAlign: "left" }}>
              <thead>
                <tr style={{ background: "#1e3a5f", color: "#ffffff" }}>
                  {COLUMN_DEFS.filter((c) => visibleCols.includes(c.key)).map((col) => {
                    const isSorted = sortKey === col.key;
                    return (
                      <th
                        key={col.key}
                        onClick={() => handleSort(col.key)}
                        style={{
                          padding: "11px 12px",
                          fontWeight: 600,
                          fontSize: "12px",
                          cursor: "pointer",
                          userSelect: "none",
                          whiteSpace: "nowrap",
                          textAlign: col.align || "left",
                          borderRight: "1px solid rgba(255,255,255,0.12)",
                        }}
                      >
                        {col.label}{" "}
                        <span style={{ opacity: isSorted ? 1 : 0.45, fontSize: "10px" }}>
                          {isSorted ? (sortDir === "asc" ? "▲" : "▼") : "⇅"}
                        </span>
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody>
                {loading ? (
                  <tr>
                    <td colSpan={visibleCols.length} style={{ padding: "28px", textAlign: "center", color: "#64748b" }}>
                      Loading records from Main Sheet...
                    </td>
                  </tr>
                ) : paginatedOrders.length === 0 ? (
                  <tr>
                    <td colSpan={visibleCols.length} style={{ padding: "28px", textAlign: "center", color: "#64748b" }}>
                      No matching orders found. Try clearing or adjusting your filters.
                    </td>
                  </tr>
                ) : (
                  paginatedOrders.map((row, idx) => (
                    <tr
                      key={`${row.PONo}-${row.SKU}-${idx}`}
                      style={{
                        background: idx % 2 === 0 ? "#ffffff" : "#f8fafc",
                        borderBottom: "1px solid #e2e8f0",
                      }}
                    >
                      {COLUMN_DEFS.filter((c) => visibleCols.includes(c.key)).map((col) => {
                        const raw = row[col.key];
                        let display: React.ReactNode = String(raw ?? "");

                        if (col.key === "QTY") {
                          display = Number(raw || 0).toLocaleString();
                        } else if (col.key === "Price") {
                          display = `$${Number(raw || 0).toFixed(2)}`;
                        } else if (col.key === "InvoiceValue") {
                          display = `$${Number(raw || 0).toLocaleString(undefined, {
                            minimumFractionDigits: 2,
                            maximumFractionDigits: 2,
                          })}`;
                        } else if (col.key === "Status") {
                          const s = String(raw || "");
                          const isDelivered = s.toLowerCase().includes("deliver");
                          display = (
                            <span
                              style={{
                                padding: "2px 8px",
                                borderRadius: "999px",
                                fontSize: "11px",
                                fontWeight: 700,
                                background: isDelivered ? "#dcfce7" : "#fef3c7",
                                color: isDelivered ? "#166534" : "#92400e",
                              }}
                            >
                              {s || "-"}
                            </span>
                          );
                        }

                        return (
                          <td
                            key={col.key}
                            style={{
                              padding: "10px 12px",
                              whiteSpace: "nowrap",
                              textAlign: col.align || "left",
                              fontWeight: col.key === "InvoiceValue" || col.key === "SKU" ? 600 : 400,
                            }}
                          >
                            {display}
                          </td>
                        );
                      })}
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>

          {/* Pagination Footer */}
          <div
            style={{
              padding: "12px 18px",
              background: "#f8fafc",
              borderTop: "1px solid #e2e8f0",
              display: "flex",
              justifyContent: "space-between",
              alignItems: "center",
              flexWrap: "wrap",
              gap: "10px",
              fontSize: "13px",
              color: "#475569",
            }}
          >
            <div>
              Showing{" "}
              <strong>
                {filteredOrders.length === 0 ? 0 : (currentPage - 1) * pageSize + 1}
              </strong>{" "}
              to{" "}
              <strong>
                {Math.min(currentPage * pageSize, filteredOrders.length)}
              </strong>{" "}
              of <strong>{filteredOrders.length.toLocaleString()}</strong> filtered entries
            </div>

            <div style={{ display: "flex", gap: "6px", alignItems: "center" }}>
              <button
                onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                disabled={currentPage <= 1}
                style={{
                  padding: "6px 12px",
                  borderRadius: "6px",
                  border: "1px solid #cbd5e1",
                  background: currentPage <= 1 ? "#e2e8f0" : "#fff",
                  cursor: currentPage <= 1 ? "not-allowed" : "pointer",
                  fontWeight: 600,
                }}
              >
                Previous
              </button>
              <span style={{ padding: "0 8px", fontWeight: 600 }}>
                Page {currentPage} of {totalPages}
              </span>
              <button
                onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                disabled={currentPage >= totalPages}
                style={{
                  padding: "6px 12px",
                  borderRadius: "6px",
                  border: "1px solid #cbd5e1",
                  background: currentPage >= totalPages ? "#e2e8f0" : "#fff",
                  cursor: currentPage >= totalPages ? "not-allowed" : "pointer",
                  fontWeight: 600,
                }}
              >
                Next
              </button>
            </div>
          </div>
        </section>
      </main>
    </div>
  );
}
