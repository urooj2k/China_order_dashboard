import { NextRequest, NextResponse } from "next/server";
import {
  appendRowsToTable,
  getTableRows,
  EXCEL_FORMULA_COLUMNS,
} from "@/lib/graphExcel";

export const dynamic = "force-dynamic";

export async function POST(req: NextRequest) {
  try {
    const body = await req.json();
    const incomingRows: Record<string, unknown>[] = Array.isArray(body?.rows) ? body.rows : [];

    if (incomingRows.length === 0) {
      return NextResponse.json({ error: "No rows provided" }, { status: 400 });
    }

    const { headers } = await getTableRows();

    const values2D = incomingRows.map((rawRow) => {
      const normalizedInput: Record<string, unknown> = {};
      for (const [k, v] of Object.entries(rawRow)) {
        normalizedInput[k.trim().toLowerCase()] = v;
      }

      return headers.map((colName) => {
        if (EXCEL_FORMULA_COLUMNS.has(colName)) {
          return null;
        }

        const val =
          rawRow[colName] !== undefined
            ? rawRow[colName]
            : normalizedInput[colName.trim().toLowerCase()];

        if (val === undefined || val === null || val === "") return "";

        if (colName === "QTY" || colName === "Price") {
          const num = Number(val);
          return Number.isNaN(num) ? val : num;
        }

        return val;
      });
    });

    await appendRowsToTable(values2D);

    return NextResponse.json({
      ok: true,
      insertedCount: values2D.length,
    });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : "Unknown error";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
