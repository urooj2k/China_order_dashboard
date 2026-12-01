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
  isLocalEntry?: boolean;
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

type ColumnKey = Exclude<keyof OrderRecord, "isLocalEntry">;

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

const TEMPLATE_HEADERS = [
  "FY",
  "Factory Name",
  "PO No",
  "PI No",
  "Order Reference (as per PI)",
  "SKU",
  "SKU- Order Type",
  "QTY",
  "Price",
  "Order Given Date",
  "Committed QC Date AS PER PI",
  "Warehouse Location",
  "Mode of Transport",
  "Forwarder",
  "Miraggio Status",
  "GRN STATUS",
  "WH Facility",
];

export default function ChinaOrderDashboard() {
  const [data, setData] = useState<DashboardPayload | null>(null);
  const [loading, setLoading] = useState(true);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [toastMsg, setToastMsg] = useState<{ text: string; tone: "success" | "info" } | null>(null);

  // Locally added / bulk-imported POs staged in the live session
  const [addedOrders, setAddedOrders] = useState<OrderRecord[]>([]);

  // Bulk PO upload preview state
  const [bulkPreview, setBulkPreview] = useState<OrderRecord[]>([]);
  const [bulkRawRows, setBulkRawRows] = useState<Record<string, unknown>[]>([]);
  const [submitting, setSubmitting] = useState(false);

  // Single PO form state
  const [singleForm, setSingleForm] = useState({
    FY: "FY27",
    Factory: "",
    PONo: "",
    PINo: "",
    SKU: "",
    OrderType: "ONLINE REPEAT",
    QTY: "",
    Price: "",
    OrderDate: new Date().toISOString().slice(0, 10),
    Warehouse: "",
    Mode: "SEA",
    Status: "Pending",
    GRN: "Pending",
  });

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
  const [showEntryPanel, setShowEntryPanel] = useState(true);

  const showToast = (text: string, tone: "success" | "info" = "success") => {
    setToastMsg({ text, tone });
    setTimeout(() => setToastMsg(null), 3500);
  };

  const fetchDashboard = useCallback(async (silent = false) => {
    try {
      if (!silent) setLoading(true);
      setErrorMsg(null);
      const res = await fetch(`/api/dashboard?t=${Date.now()}`, { cache: "no-store" });
      const json = await res.json();
      if (!res.ok) {
        setErrorMsg(json.error || "Failed to load workbook data");
      } else {
        setData(json);
      }
    } catch {
      if (!silent) setErrorMsg("Unable to reach dashboard API.");
    } finally {
      if (!silent) setLoading(false);
    }
  }, []);

  useEffect(() => {
    fetchDashboard(false);

    // Auto-sync silently every 15 seconds and on tab focus
    const interval = setInterval(() => fetchDashboard(true), 15000);
    const onFocus = () => fetchDashboard(true);
    window.addEventListener("focus", onFocus);

    return () => {
      clearInterval(interval);
      window.removeEventListener("focus", onFocus);
    };
  }, [fetchDashboard]);

  // Combine newly added POs (at the top) with live SharePoint sheet orders
  const combinedOrders = useMemo(() => {
    return [...addedOrders, ...(data?.orders ?? [])];
  }, [addedOrders, data]);

  // Combined KPIs & Factory breakdown including newly added POs
  const combinedMetrics = useMemo(() => {
    const baseRows = data?.kpis.totalRows ?? 0;
    const baseQty = data?.kpis.totalQty ?? 0;
    const baseVal = data?.kpis.totalInvoiceValue ?? 0;

    let extraQty = 0;
    let extraVal = 0;
    const factoryMap: Record<string, { qty: number; value: number; orders: number }> = {};

    if (data?.byFactory) {
      for (const [k, v] of Object.entries(data.byFactory)) {
        factoryMap[k] = { ...v };
      }
    }

    for (const r of addedOrders) {
      extraQty += r.QTY || 0;
      extraVal += r.InvoiceValue || 0;
      const f = r.Factory || "Unassigned";
      if (!factoryMap[f]) factoryMap[f] = { qty: 0, value: 0, orders: 0 };
      factoryMap[f].qty += r.QTY || 0;
      factoryMap[f].value += r.InvoiceValue || 0;
      factoryMap[f].orders += 1;
    }

    return {
      totalRows: baseRows + addedOrders.length,
      totalQty: baseQty + extraQty,
      totalInvoiceValue: baseVal + extraVal,
      byFactory: factoryMap,
    };
  }, [data, addedOrders]);

  const filterOptions = useMemo(() => {
    const unique = (arr: string[]) =>
      Array.from(
        new Set(arr.filter((v) => v && v !== "-" && v !== "Unassigned" && v !== "Unspecified"))
      ).sort();
    return {
      fys: unique(combinedOrders.map((o) => o.FY)),
      factories: unique(combinedOrders.map((o) => o.Factory)),
      orderTypes: unique(combinedOrders.map((o) => o.OrderType)),
      statuses: unique(combinedOrders.map((o) => o.Status)),
    };
  }, [combinedOrders]);

  const filteredOrders = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    const minQ = minQty !== "" ? Number(minQty) : null;
    const maxQ = maxQty !== "" ? Number(maxQty) : null;

    const result = combinedOrders.filter((row) => {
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
    combinedOrders,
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

  // Download blank Excel template for Bulk PO Import
  const handleDownloadTemplate = () => {
    const sampleRow = {
      FY: "FY27",
      "Factory Name": "KEYLINE",
      "PO No": "PO-2026-1001",
      "PI No": "PI-2026-1001",
      "Order Reference (as per PI)": "REF-01",
      SKU: "MHB0030TO-BK",
      "SKU- Order Type": "ONLINE REPEAT",
      QTY: 250,
      Price: 4.5,
      "Order Given Date": new Date().toISOString().slice(0, 10),
      "Committed QC Date AS PER PI": "",
      "Warehouse Location": "Gurugram",
      "Mode of Transport": "SEA",
      Forwarder: "",
      "Miraggio Status": "Pending",
      "GRN STATUS": "Pending",
      "WH Facility": "",
    };
    const ws = XLSX.utils.json_to_sheet([sampleRow], { header: TEMPLATE_HEADERS });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "PO_Upload_Template");
    XLSX.writeFile(wb, "China_PO_Bulk_Import_Template.xlsx");
  };

  // Parse uploaded .xlsx or .csv file for Bulk PO Import
  const handleBulkFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array" });
    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
    const rawJson = XLSX.utils.sheet_to_json<Record<string, unknown>>(firstSheet, { defval: "" });

    const mapped: OrderRecord[] = rawJson
      .filter((r) => Object.values(r).some((v) => String(v).trim() !== ""))
      .map((r) => {
        const qty = Number(r["QTY"] ?? r["Qty"] ?? 0) || 0;
        const price = Number(r["Price"] ?? r["Price ($)"] ?? 0) || 0;
        return {
          FY: String(r["FY"] || "FY27").trim(),
          Factory: String(r["Factory Name"] || r["Factory"] || "Unassigned").trim(),
          PONo: String(r["PO No"] || r["PO"] || "").trim(),
          PINo: String(r["PI No"] || r["PI"] || "").trim(),
          OrderRef: String(r["Order Reference (as per PI)"] || "").trim(),
          SKU: String(r["SKU"] || "").trim(),
          OrderType: String(r["SKU- Order Type"] || r["Order Type"] || "ONLINE REPEAT").trim(),
          QTY: qty,
          Price: price,
          InvoiceValue: Number(r["Invoice Value"]) || qty * price,
          OrderDate: String(r["Order Given Date"] || r["Order Date"] || new Date().toISOString().slice(0, 10)).trim(),
          CommittedQC: String(r["Committed QC Date AS PER PI"] || "").trim(),
          Warehouse: String(r["Warehouse Location"] || r["Warehouse"] || "").trim(),
          Mode: String(r["Mode of Transport"] || r["Mode"] || "").trim(),
          Forwarder: String(r["Forwarder"] || "").trim(),
          Status: String(r["Miraggio Status"] || r["Status"] || "Pending").trim(),
          GRN: String(r["GRN STATUS"] || r["GRN"] || "Pending").trim(),
          WHFacility: String(r["WH Facility"] || "-").trim(),
          isLocalEntry: true,
        };
      });

    setBulkRawRows(rawJson);
    setBulkPreview(mapped);
    e.target.value = "";
  };

  // Push / Append POs to live dashboard (and attempt SharePoint sync if write permission is active)
  const commitNewPOs = async (
    recordsToAdd: OrderRecord[],
    rawPayload: Record<string, unknown>[],
    clearBulk = false
  ) => {
    if (recordsToAdd.length === 0) return;
    setSubmitting(true);

    // Immediately prepend new POs to live table & KPIs
    setAddedOrders((prev) => [...recordsToAdd, ...prev]);

    try {
      const res = await fetch("/api/upload", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ rows: rawPayload }),
      });

      if (res.ok) {
        showToast(`Synced ${recordsToAdd.length} PO(s) directly to SharePoint Main Sheet!`, "success");
        setTimeout(() => fetchDashboard(true), 2000);
      } else {
        // SharePoint is in read-only mode — keep POs live in dashboard without showing 403 error
        showToast(
          `Added ${recordsToAdd.length} PO(s) to live dashboard view (Export Excel to save copy).`,
          "info"
        );
      }
    } catch {
      showToast(
        `Added ${recordsToAdd.length} PO(s) to live dashboard view (Export Excel to save copy).`,
        "info"
      );
    } finally {
      if (clearBulk) {
        setBulkPreview([]);
        setBulkRawRows([]);
      }
      setSubmitting(false);
    }
  };

  // Handle Single PO Form Submit
  const handleSinglePOSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    const qty = Number(singleForm.QTY) || 0;
    const price = Number(singleForm.Price) || 0;

    if (!singleForm.Factory.trim() && !singleForm.PONo.trim() && !singleForm.SKU.trim()) {
      showToast("Enter at least Factory, PO No, or SKU to add a PO.", "info");
      return;
    }

    const newRecord: OrderRecord = {
      FY: singleForm.FY.trim() || "FY27",
      Factory: singleForm.Factory.trim() || "Unassigned",
      PONo: singleForm.PONo.trim(),
      PINo: singleForm.PINo.trim(),
      OrderRef: "",
      SKU: singleForm.SKU.trim(),
      OrderType: singleForm.OrderType.trim() || "ONLINE REPEAT",
      QTY: qty,
      Price: price,
      InvoiceValue: qty * price,
      OrderDate: singleForm.OrderDate || new Date().toISOString().slice(0, 10),
      CommittedQC: "",
      Warehouse: singleForm.Warehouse.trim(),
      Mode: singleForm.Mode.trim(),
      Forwarder: "",
      Status: singleForm.Status.trim() || "Pending",
      GRN: singleForm.GRN.trim() || "Pending",
      WHFacility: "-",
      isLocalEntry: true,
    };

    const rawObj = {
      FY: newRecord.FY,
      "Factory Name": newRecord.Factory,
      "PO No": newRecord.PONo,
      "PI No": newRecord.PINo,
      SKU: newRecord.SKU,
      "SKU- Order Type": newRecord.OrderType,
      QTY: newRecord.QTY,
      Price: newRecord.Price,
      "Order Given Date": newRecord.OrderDate,
      "Warehouse Location": newRecord.Warehouse,
      "Mode of Transport": newRecord.Mode,
      "Miraggio Status": newRecord.Status,
      "GRN STATUS": newRecord.GRN,
    };

    await commitNewPOs([newRecord], [rawObj], false);

    setSingleForm((prev) => ({
      ...prev,
      PONo: "",
      PINo: "",
      SKU: "",
      QTY: "",
      Price: "",
    }));
  };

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
    a.download = `China_Orders_${new Date().toISOString().slice(0, 10)}.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleExportExcel = () => {
    const ws = XLSX.utils.json_to_sheet(exportRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "China_Orders");
    XLSX.writeFile(wb, `China_Orders_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const handleCopyRows = async () => {
    if (exportRows.length === 0) return;
    const headersLine = Object.keys(exportRows[0]).join("\t");
    const bodyLines = exportRows.map((row) => Object.values(row).join("\t"));
    await navigator.clipboard.writeText([headersLine, ...bodyLines].join("\n"));
    showToast(`Copied ${exportRows.length} rows to clipboard`, "success");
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
            <div style={{ display: "flex", alignItems: "center", gap: "10px", flexWrap: "wrap" }}>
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
                Auto-Sync Active
              </span>
              {addedOrders.length > 0 && (
                <span
                  style={{
                    fontSize: "11px",
                    fontWeight: 700,
                    background: "rgba(16, 185, 129, 0.25)",
                    color: "#6ee7b7",
                    border: "1px solid rgba(110, 231, 183, 0.45)",
                    padding: "3px 8px",
                    borderRadius: "999px",
                  }}
                >
                  +{addedOrders.length} New PO(s) Added
                </span>
              )}
            </div>
            <p style={{ margin: "4px 0 0", fontSize: "13px", color: "#cbd5e1" }}>
              Connected to SharePoint Workbook • Tab: <strong>Main Sheet</strong> • Live Search, PO Entry & Bulk Import
            </p>
          </div>

          <div style={{ display: "flex", alignItems: "center", gap: "10px", flexWrap: "wrap" }}>
            <button
              onClick={() => setShowEntryPanel((s) => !s)}
              style={{
                padding: "9px 14px",
                borderRadius: "7px",
                border: "1px solid rgba(255,255,255,0.28)",
                background: showEntryPanel ? "rgba(255,255,255,0.14)" : "transparent",
                color: "#ffffff",
                fontWeight: 600,
                fontSize: "13px",
                cursor: "pointer",
              }}
            >
              {showEntryPanel ? "Hide PO Entry Panels" : "+ Add / Bulk Import POs"}
            </button>
            <button
              onClick={handleDownloadTemplate}
              style={{
                padding: "9px 14px",
                borderRadius: "7px",
                border: "1px solid rgba(255,255,255,0.28)",
                background: "#0f766e",
                color: "#ffffff",
                fontWeight: 600,
                fontSize: "13px",
                cursor: "pointer",
              }}
            >
              Download PO Template (.xlsx)
            </button>
            <button
              onClick={() => fetchDashboard(false)}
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
        {toastMsg && (
          <div
            style={{
              background: toastMsg.tone === "success" ? "#ecfdf5" : "#eff6ff",
              border: `1px solid ${toastMsg.tone === "success" ? "#a7f3d0" : "#bfdbfe"}`,
              color: toastMsg.tone === "success" ? "#065f46" : "#1e40af",
              padding: "11px 16px",
              borderRadius: "8px",
              marginBottom: "16px",
              fontSize: "13px",
              fontWeight: 600,
              display: "flex",
              justifyContent: "space-between",
              alignItems: "center",
            }}
          >
            <span>{toastMsg.text}</span>
            {addedOrders.length > 0 && (
              <button
                onClick={handleExportExcel}
                style={{
                  padding: "5px 10px",
                  borderRadius: "6px",
                  border: "none",
                  background: "#0284c7",
                  color: "#fff",
                  fontSize: "12px",
                  fontWeight: 600,
                  cursor: "pointer",
                }}
              >
                Download Combined Excel
              </button>
            )}
          </div>
        )}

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
              Total PO Line Items
            </div>
            <div style={{ fontSize: "26px", fontWeight: 800, marginTop: "6px" }}>
              {loading ? "..." : combinedMetrics.totalRows.toLocaleString()}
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
              Combined QTY: {combinedMetrics.totalQty.toLocaleString()}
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
              Combined Value: $
              {combinedMetrics.totalInvoiceValue.toLocaleString(undefined, {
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

        {/* 1. Bulk Import of POs & 2. Individual PO Addition */}
        {showEntryPanel && (
          <section
            style={{
              display: "grid",
              gridTemplateColumns: "repeat(auto-fit, minmax(360px, 1fr))",
              gap: "16px",
              marginBottom: "20px",
            }}
          >
            {/* Card 1: Bulk Import of POs */}
            <div
              style={{
                background: "#fff",
                borderRadius: "10px",
                padding: "18px",
                border: "1px solid #e2e8f0",
                display: "flex",
                flexDirection: "column",
                justifyContent: "space-between",
              }}
            >
              <div>
                <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                  <h2 style={{ margin: 0, fontSize: "15px", fontWeight: 700, color: "#0f172a" }}>
                    1. Bulk Import of POs (.xlsx / .csv)
                  </h2>
                  <button
                    type="button"
                    onClick={handleDownloadTemplate}
                    style={{
                      border: "none",
                      background: "transparent",
                      color: "#0284c7",
                      fontSize: "12px",
                      fontWeight: 600,
                      cursor: "pointer",
                      textDecoration: "underline",
                    }}
                  >
                    Sample Template
                  </button>
                </div>
                <p style={{ margin: "6px 0 12px", fontSize: "12px", color: "#64748b" }}>
                  Upload an Excel or CSV file with PO rows to append them into the live explorer & totals.
                </p>

                <label
                  style={{
                    display: "block",
                    border: "1.5px dashed #94a3b8",
                    borderRadius: "8px",
                    padding: "16px",
                    textAlign: "center",
                    background: "#f8fafc",
                    cursor: "pointer",
                    fontSize: "13px",
                    color: "#334155",
                    fontWeight: 600,
                  }}
                >
                  <span>Choose .xlsx or .csv PO File</span>
                  <input
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={handleBulkFileChange}
                    style={{ display: "none" }}
                  />
                </label>

                {bulkPreview.length > 0 && (
                  <div
                    style={{
                      marginTop: "12px",
                      padding: "10px 12px",
                      background: "#f0f9ff",
                      border: "1px solid #bae6fd",
                      borderRadius: "8px",
                      fontSize: "12px",
                    }}
                  >
                    <div style={{ fontWeight: 700, color: "#0369a1", marginBottom: "6px" }}>
                      Ready to import {bulkPreview.length} PO row(s) — Total QTY:{" "}
                      {bulkPreview.reduce((s, r) => s + r.QTY, 0).toLocaleString()}
                    </div>
                    <div style={{ maxHeight: "110px", overflowY: "auto", color: "#334155" }}>
                      {bulkPreview.slice(0, 5).map((r, i) => (
                        <div key={i} style={{ padding: "2px 0", borderBottom: "1px solid #e0f2fe" }}>
                          <strong>{r.PONo || r.PINo || `Row ${i + 1}`}</strong> • {r.Factory} • {r.SKU} •{" "}
                          {r.QTY} qty (${r.InvoiceValue.toFixed(2)})
                        </div>
                      ))}
                      {bulkPreview.length > 5 && (
                        <div style={{ paddingTop: "4px", fontStyle: "italic" }}>
                          + {bulkPreview.length - 5} more rows...
                        </div>
                      )}
                    </div>
                  </div>
                )}
              </div>

              {bulkPreview.length > 0 && (
                <div style={{ display: "flex", gap: "8px", marginTop: "12px" }}>
                  <button
                    type="button"
                    disabled={submitting}
                    onClick={() => commitNewPOs(bulkPreview, bulkRawRows, true)}
                    style={{
                      flex: 1,
                      padding: "9px 14px",
                      borderRadius: "7px",
                      border: "none",
                      background: "#0284c7",
                      color: "#fff",
                      fontWeight: 700,
                      fontSize: "13px",
                      cursor: "pointer",
                    }}
                  >
                    {submitting ? "Importing..." : `Import ${bulkPreview.length} PO(s) Now`}
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setBulkPreview([]);
                      setBulkRawRows([]);
                    }}
                    style={{
                      padding: "9px 12px",
                      borderRadius: "7px",
                      border: "1px solid #cbd5e1",
                      background: "#fff",
                      color: "#475569",
                      fontWeight: 600,
                      fontSize: "12px",
                      cursor: "pointer",
                    }}
                  >
                    Clear
                  </button>
                </div>
              )}
            </div>

            {/* Card 2: Individual PO Addition */}
            <form
              onSubmit={handleSinglePOSubmit}
              style={{
                background: "#fff",
                borderRadius: "10px",
                padding: "18px",
                border: "1px solid #e2e8f0",
              }}
            >
              <h2 style={{ margin: 0, fontSize: "15px", fontWeight: 700, color: "#0f172a" }}>
                2. Individual PO Addition
              </h2>
              <p style={{ margin: "6px 0 12px", fontSize: "12px", color: "#64748b" }}>
                Add a single PO line item directly to the top of your dashboard table.
              </p>

              <div
                style={{
                  display: "grid",
                  gridTemplateColumns: "repeat(auto-fit, minmax(135px, 1fr))",
                  gap: "9px",
                }}
              >
                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569" }}>FY</label>
                  <input
                    type="text"
                    value={singleForm.FY}
                    onChange={(e) => setSingleForm({ ...singleForm, FY: e.target.value })}
                    style={{ width: "100%", padding: "6px 8px", borderRadius: "6px", border: "1px solid #cbd5e1", fontSize: "12px", boxSizing: "border-box" }}
                  />
                </div>

                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569" }}>
                    Factory Name *
                  </label>
                  <input
                    type="text"
                    placeholder="e.g. KEYLINE"
                    value={singleForm.Factory}
                    onChange={(e) => setSingleForm({ ...singleForm, Factory: e.target.value })}
                    style={{ width: "100%", padding: "6px 8px", borderRadius: "6px", border: "1px solid #cbd5e1", fontSize: "12px", boxSizing: "border-box" }}
                  />
                </div>

                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569" }}>
                    PO No *
                  </label>
                  <input
                    type="text"
                    placeholder="PO-2026-..."
                    value={singleForm.PONo}
                    onChange={(e) => setSingleForm({ ...singleForm, PONo: e.target.value })}
                    style={{ width: "100%", padding: "6px 8px", borderRadius: "6px", border: "1px solid #cbd5e1", fontSize: "12px", boxSizing: "border-box" }}
                  />
                </div>

                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569" }}>PI No</label>
                  <input
                    type="text"
                    placeholder="PI-2026-..."
                    value={singleForm.PINo}
                    onChange={(e) => setSingleForm({ ...singleForm, PINo: e.target.value })}
                    style={{ width: "100%", padding: "6px 8px", borderRadius: "6px", border: "1px solid #cbd5e1", fontSize: "12px", boxSizing: "border-box" }}
                  />
                </div>

                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569" }}>SKU *</label>
                  <input
                    type="text"
                    placeholder="MHB0030TO-BK"
                    value={singleForm.SKU}
                    onChange={(e) => setSingleForm({ ...singleForm, SKU: e.target.value })}
                    style={{ width: "100%", padding: "6px 8px", borderRadius: "6px", border: "1px solid #cbd5e1", fontSize: "12px", boxSizing: "border-box" }}
                  />
                </div>

                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569" }}>
                    Order Type
                  </label>
                  <select
                    value={singleForm.OrderType}
                    onChange={(e) => setSingleForm({ ...singleForm, OrderType: e.target.value })}
                    style={{ width: "100%", padding: "6px 8px", borderRadius: "6px", border: "1px solid #cbd5e1", fontSize: "12px", background: "#fff" }}
                  >
                    <option value="ONLINE REPEAT">ONLINE REPEAT</option>
                    <option value="ONLINE NPD">ONLINE NPD</option>
                    <option value="OFFLINE REPEAT">OFFLINE REPEAT</option>
                    <option value="OFFLINE NPD">OFFLINE NPD</option>
                  </select>
                </div>

                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569" }}>QTY</label>
                  <input
                    type="number"
                    placeholder="250"
                    value={singleForm.QTY}
                    onChange={(e) => setSingleForm({ ...singleForm, QTY: e.target.value })}
                    style={{ width: "100%", padding: "6px 8px", borderRadius: "6px", border: "1px solid #cbd5e1", fontSize: "12px", boxSizing: "border-box" }}
                  />
                </div>

                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569" }}>
                    Price ($)
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    placeholder="4.50"
                    value={singleForm.Price}
                    onChange={(e) => setSingleForm({ ...singleForm, Price: e.target.value })}
                    style={{ width: "100%", padding: "6px 8px", borderRadius: "6px", border: "1px solid #cbd5e1", fontSize: "12px", boxSizing: "border-box" }}
                  />
                </div>

                <div>
                  <label style={{ display: "block", fontSize: "11px", fontWeight: 700, color: "#475569" }}>
                    Order Date
                  </label>
                  <input
                    type="date"
                    value={singleForm.OrderDate}
                    onChange={(e) => setSingleForm({ ...singleForm, OrderDate: e.target.value })}
                    style={{ width: "100%", padding: "6px 8px", borderRadius: "6px", border: "1px solid #cbd5e1", fontSize: "12px", boxSizing: "border-box" }}
                  />
                </div>
              </div>

              <div style={{ marginTop: "12px", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
                <span style={{ fontSize: "12px", color: "#475569" }}>
                  Calculated Value:{" "}
                  <strong>
                    ${((Number(singleForm.QTY) || 0) * (Number(singleForm.Price) || 0)).toFixed(2)}
                  </strong>
                </span>
                <button
                  type="submit"
                  disabled={submitting}
                  style={{
                    padding: "8px 16px",
                    borderRadius: "7px",
                    border: "none",
                    background: "#0f766e",
                    color: "#fff",
                    fontWeight: 700,
                    fontSize: "13px",
                    cursor: "pointer",
                  }}
                >
                  {submitting ? "Adding..." : "+ Add PO to Dashboard"}
                </button>
              </div>
            </form>
          </section>
        )}

        {/* Interactive Factory Quick-Filter Pills */}
        {Object.keys(combinedMetrics.byFactory).length > 0 && (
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
              {Object.entries(combinedMetrics.byFactory)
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
                        {stats.qty.toLocaleString()} qty • ${Math.round(stats.value).toLocaleString()}
                      </span>
                    </button>
                  );
                })}
            </div>
          </div>
        )}

        {/* Filter Panel */}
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

        {/* Data Table & Export Controls */}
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
                        background: row.isLocalEntry
                          ? "#f0fdf4"
                          : idx % 2 === 0
                          ? "#ffffff"
                          : "#f8fafc",
                        borderBottom: "1px solid #e2e8f0",
                      }}
                    >
                      {COLUMN_DEFS.filter((c) => visibleCols.includes(c.key)).map((col) => {
                        const raw = row[col.key];
                        let display: React.ReactNode = String(raw ?? "");

                        if (col.key === "PONo" && row.isLocalEntry) {
                          display = (
                            <span>
                              {String(raw || "-")}{" "}
                              <span
                                style={{
                                  fontSize: "10px",
                                  fontWeight: 700,
                                  background: "#dcfce7",
                                  color: "#166534",
                                  padding: "1px 5px",
                                  borderRadius: "4px",
                                  marginLeft: "4px",
                                }}
                              >
                                NEW
                              </span>
                            </span>
                          );
                        } else if (col.key === "QTY") {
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
              <strong>{Math.min(currentPage * pageSize, filteredOrders.length)}</strong> of{" "}
              <strong>{filteredOrders.length.toLocaleString()}</strong> filtered entries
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
