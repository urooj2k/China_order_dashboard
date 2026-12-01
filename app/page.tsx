"use client";

import React, { useCallback, useEffect, useState } from "react";
import * as XLSX from "xlsx";

interface DashboardPayload {
  kpis: {
    totalRows: number;
    totalQty: number;
    totalInvoiceValue: number;
  };
  byFactory: Record<string, { qty: number; value: number; orders: number }>;
  byOrderType: Record<string, { qty: number; value: number; orders: number }>;
  recentRows: Array<{
    FY: string;
    Factory: string;
    PONo: string;
    PINo: string;
    SKU: string;
    OrderType: string;
    QTY: number;
    Price: number;
    InvoiceValue: number;
    OrderDate: string;
    Status: string;
    GRN: string;
  }>;
}

const TEMPLATE_COLUMNS = [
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
  "Order Confirmation Date by Miraggio",
  "Invoice Recveived Date by Factory",
  "Shipment Ready Date After Advance Payment",
  "Packing List Receipt Date fom Factory",
  "Committed QC Date AS PER PI",
  "Warehouse Location",
  "Mode of Transport",
  "Forwarder",
  "Miraggio Status",
  "WH Facility",
];

export default function ChinaOrderDashboard() {
  const [data, setData] = useState<DashboardPayload | null>(null);
  const [loading, setLoading] = useState(true);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [uploading, setUploading] = useState(false);
  const [statusMsg, setStatusMsg] = useState<string | null>(null);
  const [previewRows, setPreviewRows] = useState<Record<string, unknown>[]>([]);

  const [singleRow, setSingleRow] = useState({
    FY: "FY27",
    "Factory Name": "",
    "PO No": "",
    "PI No": "",
    SKU: "",
    "SKU- Order Type": "ONLINE REPEAT",
    QTY: "",
    Price: "",
    "Order Given Date": new Date().toISOString().slice(0, 10),
    "Warehouse Location": "GURGAON",
  });

  const fetchDashboard = useCallback(async () => {
    try {
      setErrorMsg(null);
      const res = await fetch("/api/dashboard", { cache: "no-store" });
      const json = await res.json();
      if (!res.ok) {
        setErrorMsg(json.error || "Failed to load dashboard");
      } else {
        setData(json);
      }
    } catch {
      setErrorMsg("Network error connecting to dashboard API.");
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    fetchDashboard();
    const timer = setInterval(fetchDashboard, 30000);
    return () => clearInterval(timer);
  }, [fetchDashboard]);

  const downloadTemplate = () => {
    const sample = [
      {
        FY: "FY27",
        "Factory Name": "SANHAO",
        "PO No": "POFK/26-27/0001",
        "PI No": "SB20261014-1",
        "Order Reference (as per PI)": "SBNPD1014",
        SKU: "MRB0003CC-IV",
        "SKU- Order Type": "ONLINE NPD",
        QTY: 500,
        Price: 4.0,
        "Order Given Date": "2026-10-14",
        "Order Confirmation Date by Miraggio": "2026-10-14",
        "Invoice Recveived Date by Factory": "2026-10-20",
        "Shipment Ready Date After Advance Payment": "",
        "Packing List Receipt Date fom Factory": "",
        "Committed QC Date AS PER PI": "2026-11-25",
        "Warehouse Location": "GURGAON",
        "Mode of Transport": "SEA",
        Forwarder: "UNITED CARGO",
        "Miraggio Status": "In Production",
        "WH Facility": "Luhari",
      },
    ];
    const ws = XLSX.utils.json_to_sheet(sample, { header: TEMPLATE_COLUMNS });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Bulk_Upload");
    XLSX.writeFile(wb, "China_Master_Bulk_Template.xlsx");
  };

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setStatusMsg(null);

    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: "array", cellDates: true });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const parsed = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: "" });

    const cleaned = parsed
      .filter((row) => Object.values(row).some((v) => v !== "" && v !== null))
      .map((row) => {
        const out: Record<string, unknown> = {};
        for (const [k, v] of Object.entries(row)) {
          if (v instanceof Date && !Number.isNaN(v.getTime())) {
            out[k] = v.toISOString().slice(0, 10);
          } else {
            out[k] = v;
          }
        }
        return out;
      });

    setPreviewRows(cleaned);
  };

  const submitRowsToExcel = async (rowsToInsert: Record<string, unknown>[], clearPreview = false) => {
    if (rowsToInsert.length === 0) return;
    setUploading(true);
    setStatusMsg(null);

    try {
      const res = await fetch("/api/upload", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ rows: rowsToInsert }),
      });
      const result = await res.json();

      if (!res.ok) {
        setStatusMsg(`Error: ${result.error}`);
      } else {
        setStatusMsg(`Success! Added ${result.insertedCount} row(s) below existing entries on Main Sheet.`);
        if (clearPreview) setPreviewRows([]);
        await fetchDashboard();
      }
    } catch {
      setStatusMsg("Network error while writing to Excel 365.");
    } finally {
      setUploading(false);
    }
  };

  const handleSingleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    await submitRowsToExcel([singleRow], false);
  };

  const cardStyle: React.CSSProperties = {
    background: "#ffffff",
    border: "1px solid #e2e8f0",
    borderRadius: "12px",
    padding: "20px",
    boxShadow: "0 1px 2px rgba(0,0,0,0.04)",
  };

  const inputStyle: React.CSSProperties = {
    width: "100%",
    padding: "8px 10px",
    border: "1px solid #cbd5e1",
    borderRadius: "8px",
    fontSize: "14px",
    boxSizing: "border-box",
  };

  return (
    <div style={{ maxWidth: "1280px", margin: "0 auto", padding: "24px" }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: "12px", marginBottom: "24px" }}>
        <div>
          <h1 style={{ margin: 0, fontSize: "24px" }}>China Order Master Dashboard</h1>
          <p style={{ margin: "4px 0 0", color: "#475569", fontSize: "14px" }}>
            Live sync with SharePoint Excel 365 — Tab: <code>Main Sheet</code>
          </p>
        </div>
        <div style={{ display: "flex", gap: "10px" }}>
          <button
            onClick={downloadTemplate}
            style={{ padding: "9px 14px", borderRadius: "8px", border: "1px solid #cbd5e1", background: "#fff", cursor: "pointer", fontWeight: 600 }}
          >
            Download Upload Template (.xlsx)
          </button>
          <button
            onClick={fetchDashboard}
            style={{ padding: "9px 14px", borderRadius: "8px", border: "none", background: "#0f172a", color: "#fff", cursor: "pointer", fontWeight: 600 }}
          >
            Refresh Live Data
          </button>
        </div>
      </div>

      {errorMsg && (
        <div style={{ background: "#fef2f2", border: "1px solid #fecaca", color: "#991b1b", padding: "12px 16px", borderRadius: "8px", marginBottom: "20px" }}>
          <strong>Connection Notice:</strong> {errorMsg}
        </div>
      )}

      {statusMsg && (
        <div style={{ background: "#ecfdf5", border: "1px solid #a7f3d0", color: "#065f46", padding: "12px 16px", borderRadius: "8px", marginBottom: "20px", fontWeight: 500 }}>
          {statusMsg}
        </div>
      )}

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(240px, 1fr))", gap: "16px", marginBottom: "24px" }}>
        <div style={cardStyle}>
          <div style={{ fontSize: "12px", color: "#64748b", fontWeight: 700, textTransform: "uppercase" }}>Total Line Items</div>
          <div style={{ fontSize: "28px", fontWeight: 800, marginTop: "6px" }}>
            {loading ? "..." : (data?.kpis.totalRows ?? 0).toLocaleString()}
          </div>
        </div>
        <div style={cardStyle}>
          <div style={{ fontSize: "12px", color: "#64748b", fontWeight: 700, textTransform: "uppercase" }}>Total Order QTY</div>
          <div style={{ fontSize: "28px", fontWeight: 800, marginTop: "6px" }}>
            {loading ? "..." : (data?.kpis.totalQty ?? 0).toLocaleString()}
          </div>
        </div>
        <div style={cardStyle}>
          <div style={{ fontSize: "12px", color: "#64748b", fontWeight: 700, textTransform: "uppercase" }}>Total Invoice Value</div>
          <div style={{ fontSize: "28px", fontWeight: 800, marginTop: "6px" }}>
            {loading
              ? "..."
              : `$${(data?.kpis.totalInvoiceValue ?? 0).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`}
          </div>
        </div>
      </div>

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(380px, 1fr))", gap: "20px", marginBottom: "24px" }}>
        <div style={cardStyle}>
          <h2 style={{ marginTop: 0, fontSize: "18px" }}>1. Bulk Upload (.xlsx / .csv)</h2>
          <p style={{ fontSize: "13px", color: "#475569" }}>
            Appends new rows below existing entries on <code>Main Sheet</code>.
          </p>
          <input type="file" accept=".xlsx,.xls,.csv" onChange={handleFileUpload} style={{ marginTop: "8px" }} />

          {previewRows.length > 0 && (
            <div style={{ marginTop: "16px" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: "10px" }}>
                <span style={{ fontWeight: 600, color: "#059669" }}>{previewRows.length} rows ready</span>
                <button
                  onClick={() => submitRowsToExcel(previewRows, true)}
                  disabled={uploading}
                  style={{ padding: "9px 16px", borderRadius: "8px", border: "none", background: "#2563eb", color: "#fff", fontWeight: 600, cursor: "pointer" }}
                >
                  {uploading ? "Writing to Excel..." : "Push All Rows to Main Sheet"}
                </button>
              </div>
              <pre style={{ maxHeight: "160px", overflow: "auto", background: "#f1f5f9", padding: "10px", borderRadius: "8px", fontSize: "11px" }}>
                {JSON.stringify(previewRows.slice(0, 3), null, 2)}
              </pre>
            </div>
          )}
        </div>

        <form onSubmit={handleSingleSubmit} style={cardStyle}>
          <h2 style={{ marginTop: 0, fontSize: "18px" }}>2. Quick Single Order Entry</h2>
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr", gap: "10px" }}>
            <div>
              <label style={{ fontSize: "12px", fontWeight: 600 }}>FY</label>
              <input style={inputStyle} value={singleRow.FY} onChange={(e) => setSingleRow({ ...singleRow, FY: e.target.value })} required />
            </div>
            <div>
              <label style={{ fontSize: "12px", fontWeight: 600 }}>Factory Name</label>
              <input style={inputStyle} placeholder="e.g. KEYLINE" value={singleRow["Factory Name"]} onChange={(e) => setSingleRow({ ...singleRow, "Factory Name": e.target.value })} required />
            </div>
            <div>
              <label style={{ fontSize: "12px", fontWeight: 600 }}>PO No</label>
              <input style={inputStyle} value={singleRow["PO No"]} onChange={(e) => setSingleRow({ ...singleRow, "PO No": e.target.value })} />
            </div>
            <div>
              <label style={{ fontSize: "12px", fontWeight: 600 }}>PI No</label>
              <input style={inputStyle} value={singleRow["PI No"]} onChange={(e) => setSingleRow({ ...singleRow, "PI No": e.target.value })} required />
            </div>
            <div>
              <label style={{ fontSize: "12px", fontWeight: 600 }}>SKU</label>
              <input style={inputStyle} placeholder="e.g. MHB0001BK-BR" value={singleRow.SKU} onChange={(e) => setSingleRow({ ...singleRow, SKU: e.target.value })} required />
            </div>
            <div>
              <label style={{ fontSize: "12px", fontWeight: 600 }}>SKU- Order Type</label>
              <select style={inputStyle} value={singleRow["SKU- Order Type"]} onChange={(e) => setSingleRow({ ...singleRow, "SKU- Order Type": e.target.value })}>
                <option value="ONLINE REPEAT">ONLINE REPEAT</option>
                <option value="ONLINE NPD">ONLINE NPD</option>
              </select>
            </div>
            <div>
              <label style={{ fontSize: "12px", fontWeight: 600 }}>QTY</label>
              <input type="number" style={inputStyle} value={singleRow.QTY} onChange={(e) => setSingleRow({ ...singleRow, QTY: e.target.value })} required />
            </div>
            <div>
              <label style={{ fontSize: "12px", fontWeight: 600 }}>Price ($)</label>
              <input type="number" step="0.01" style={inputStyle} value={singleRow.Price} onChange={(e) => setSingleRow({ ...singleRow, Price: e.target.value })} required />
            </div>
          </div>
          <button
            type="submit"
            disabled={uploading}
            style={{ marginTop: "14px", width: "100%", padding: "10px", borderRadius: "8px", border: "none", background: "#059669", color: "#fff", fontWeight: 600, cursor: "pointer" }}
          >
            {uploading ? "Saving..." : "Add Entry to Main Sheet"}
          </button>
        </form>
      </div>

      {data && (
        <div style={{ ...cardStyle, marginBottom: "24px" }}>
          <h2 style={{ marginTop: 0, fontSize: "18px" }}>Factory Breakdown</h2>
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "14px", textAlign: "left" }}>
              <thead>
                <tr style={{ borderBottom: "2px solid #e2e8f0", color: "#475569" }}>
                  <th style={{ padding: "10px" }}>Factory Name</th>
                  <th style={{ padding: "10px" }}>Lines</th>
                  <th style={{ padding: "10px" }}>Total QTY</th>
                  <th style={{ padding: "10px" }}>Total Invoice Value</th>
                </tr>
              </thead>
              <tbody>
                {Object.entries(data.byFactory)
                  .sort((a, b) => b[1].value - a[1].value)
                  .map(([factory, stats]) => (
                    <tr key={factory} style={{ borderBottom: "1px solid #f1f5f9" }}>
                      <td style={{ padding: "10px", fontWeight: 600 }}>{factory}</td>
                      <td style={{ padding: "10px" }}>{stats.orders.toLocaleString()}</td>
                      <td style={{ padding: "10px" }}>{stats.qty.toLocaleString()}</td>
                      <td style={{ padding: "10px" }}>
                        ${stats.value.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                      </td>
                    </tr>
                  ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {data && (
        <div style={cardStyle}>
          <h2 style={{ marginTop: 0, fontSize: "18px" }}>Latest 20 Entries on Main Sheet</h2>
          <div style={{ overflowX: "auto" }}>
            <table style={{ width: "100%", borderCollapse: "collapse", fontSize: "13px", textAlign: "left" }}>
              <thead>
                <tr style={{ borderBottom: "2px solid #e2e8f0", color: "#475569" }}>
                  <th style={{ padding: "8px" }}>FY</th>
                  <th style={{ padding: "8px" }}>Factory</th>
                  <th style={{ padding: "8px" }}>PO No</th>
                  <th style={{ padding: "8px" }}>PI No</th>
                  <th style={{ padding: "8px" }}>SKU</th>
                  <th style={{ padding: "8px" }}>Type</th>
                  <th style={{ padding: "8px" }}>QTY</th>
                  <th style={{ padding: "8px" }}>Price</th>
                  <th style={{ padding: "8px" }}>Invoice Value</th>
                  <th style={{ padding: "8px" }}>Order Date</th>
                  <th style={{ padding: "8px" }}>Status</th>
                </tr>
              </thead>
              <tbody>
                {data.recentRows.map((r, i) => (
                  <tr key={i} style={{ borderBottom: "1px solid #f1f5f9" }}>
                    <td style={{ padding: "8px" }}>{r.FY}</td>
                    <td style={{ padding: "8px", fontWeight: 600 }}>{r.Factory}</td>
                    <td style={{ padding: "8px" }}>{r.PONo}</td>
                    <td style={{ padding: "8px" }}>{r.PINo}</td>
                    <td style={{ padding: "8px" }}>{r.SKU}</td>
                    <td style={{ padding: "8px" }}>{r.OrderType}</td>
                    <td style={{ padding: "8px" }}>{r.QTY}</td>
                    <td style={{ padding: "8px" }}>${r.Price}</td>
                    <td style={{ padding: "8px", fontWeight: 600 }}>${Number(r.InvoiceValue).toFixed(2)}</td>
                    <td style={{ padding: "8px" }}>{r.OrderDate}</td>
                    <td style={{ padding: "8px" }}>{r.Status}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
}
