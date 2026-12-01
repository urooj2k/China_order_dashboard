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

    for (const row of rows) {
      const qty = Number(row["QTY"]) || 0;
      const price = Number(row["Price"]) || 0;
      const invoiceVal = Number(row["Invoice Value"]) || qty * price;
      const factory = String(row["Factory Name"] || "Unassigned").trim();
      const orderType = String(row["SKU- Order Type"] || "Unspecified").trim();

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
    }

    const recentRows = rows
      .slice(-20)
      .reverse()
      .map((r) => ({
        FY: r["FY"],
        Factory: r["Factory Name"],
        PONo: r["PO No"],
        PINo: r["PI No"],
        SKU: r["SKU"],
        OrderType: r["SKU- Order Type"],
        QTY: r["QTY"],
        Price: r["Price"],
        InvoiceValue:
          Number(r["Invoice Value"]) || (Number(r["QTY"]) || 0) * (Number(r["Price"]) || 0),
        OrderDate: excelSerialToDateString(r["Order Given Date"]),
        Status: r["Miraggio Status"] || "-",
        GRN: r["GRN STATUS"] || "-",
      }));

    return NextResponse.json({
      kpis: {
        totalRows: rows.length,
        totalQty,
        totalInvoiceValue,
      },
      byFactory,
      byOrderType,
      headers,
      recentRows,
    });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : "Unknown error";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
