import { NextResponse } from "next/server";
import { getTableRows, excelSerialToDateString } from "@/lib/graphExcel";

export const dynamic = "force-dynamic";

export async function GET() {
  try {
    const { headers, rows } = await getTableRows();

    let totalQty = 0;
    let totalInvoiceValue = 0;
    const byFactory: Record<string, { qty: number; value: number; orders: number }> = {};
    const byOrderType: Record<string, { qty: number; value: number; orders: number }> = {};

    const normalizedRows = rows.map((r) => {
      const qty = Number(r["QTY"]) || 0;
      const price = Number(r["Price"]) || 0;
      const invoiceVal =
        Number(r["Invoice Value"]) || (qty > 0 && price > 0 ? qty * price : 0);
      const factory = String(r["Factory Name"] || "Unassigned").trim();
      const orderType = String(r["SKU- Order Type"] || "Unspecified").trim();
      const status = String(r["Miraggio Status"] || "Pending").trim();
      const fy = String(r["FY"] || "").trim();

      totalQty += qty;
      totalInvoiceValue += invoiceVal;

      if (!byFactory[factory]) byFactory[factory] = { qty: 0, value: 0, orders: 0 };
      byFactory[factory].qty += qty;
      byFactory[factory].value += invoiceVal;
      byFactory[factory].orders += 1;

      if (!byOrderType[orderType]) byOrderType[orderType] = { qty: 0, value: 0, orders: 0 };
      byOrderType[orderType].qty += qty;
      byOrderType[orderType].value += invoiceVal;
      byOrderType[orderType].orders += 1;

      return {
        FY: fy,
        Factory: factory,
        PONo: String(r["PO No"] ?? ""),
        PINo: String(r["PI No"] ?? ""),
        OrderRef: String(r["Order Reference (as per PI)"] ?? ""),
        SKU: String(r["SKU"] ?? ""),
        OrderType: orderType,
        QTY: qty,
        Price: price,
        InvoiceValue: invoiceVal,
        OrderDate: excelSerialToDateString(r["Order Given Date"]),
        CommittedQC: excelSerialToDateString(r["Committed QC Date AS PER PI"]),
        Warehouse: String(r["Warehouse Location"] ?? ""),
        Mode: String(r["Mode of Transport"] ?? ""),
        Forwarder: String(r["Forwarder"] ?? ""),
        Status: status,
        GRN: String(r["GRN STATUS"] || "-"),
        WHFacility: String(r["WH Facility"] || "-"),
      };
    });

    // Show newest rows first by default
    const allOrdersNewestFirst = [...normalizedRows].reverse();

    return NextResponse.json({
      kpis: {
        totalRows: normalizedRows.length,
        totalQty,
        totalInvoiceValue,
      },
      byFactory,
      byOrderType,
      headers,
      orders: allOrdersNewestFirst,
    });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : "Unknown error";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
