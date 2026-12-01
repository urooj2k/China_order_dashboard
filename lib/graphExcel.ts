const {
  AZURE_TENANT_ID,
  AZURE_CLIENT_ID,
  AZURE_CLIENT_SECRET,
  ONEDRIVE_USER_EMAIL = "urooj.alam@miraggiolife.com",
  EXCEL_FILE_NAME = "China Order Master Sheet Final (New).xlsx",
  EXCEL_SHEET_NAME = "Main Sheet",
} = process.env;

export const EXCEL_FORMULA_COLUMNS = new Set([
  "Invoice Value",
  "H2S",
  "P2P",
  "P2TKD",
  "QC Date to Consider",
  "QC Month",
  "QC Timeline Status",
  "Delay Days",
  "Production Days",
  "Exptd Arrival Date at Warehouse (calculated)",
  "Month (calc)",
  "Month (manual)",
  "concat",
  "Arrival Month",
  "TKD to WH",
  "Factory",
]);

let cachedDriveItem: { driveId: string; itemId: string } | null = null;

export async function getGraphToken(): Promise<string> {
  if (!AZURE_TENANT_ID || !AZURE_CLIENT_ID || !AZURE_CLIENT_SECRET) {
    throw new Error("Missing AZURE_TENANT_ID, AZURE_CLIENT_ID, or AZURE_CLIENT_SECRET.");
  }

  const tokenUrl = `https://login.microsoftonline.com/${AZURE_TENANT_ID}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    client_id: AZURE_CLIENT_ID,
    client_secret: AZURE_CLIENT_SECRET,
    scope: "https://graph.microsoft.com/.default",
    grant_type: "client_credentials",
  });

  const res = await fetch(tokenUrl, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body,
    cache: "no-store",
  });

  if (!res.ok) {
    throw new Error(`Token acquisition failed (${res.status}): ${await res.text()}`);
  }

  const data = await res.json();
  return data.access_token;
}

async function resolveWorkbookIds(token: string): Promise<{ driveId: string; itemId: string }> {
  if (cachedDriveItem) return cachedDriveItem;

  // Search directly in Urooj's OneDrive so it works regardless of which subfolder the file is in
  const query = encodeURIComponent(EXCEL_FILE_NAME);
  const searchUrl = `https://graph.microsoft.com/v1.0/users/${encodeURIComponent(
    ONEDRIVE_USER_EMAIL
  )}/drive/root/search(q='${query}')?$select=id,name,parentReference`;

  const res = await fetch(searchUrl, {
    headers: { Authorization: `Bearer ${token}` },
    cache: "no-store",
  });

  if (!res.ok) {
    throw new Error(`OneDrive lookup failed (${res.status}): ${await res.text()}`);
  }

  const data = await res.json();
  const items: Array<{ id: string; name: string; parentReference?: { driveId?: string } }> =
    data.value || [];

  const exactMatch =
    items.find((f) => f.name.toLowerCase() === EXCEL_FILE_NAME.toLowerCase()) || items[0];

  if (!exactMatch?.id || !exactMatch?.parentReference?.driveId) {
    throw new Error(`Could not find "${EXCEL_FILE_NAME}" in ${ONEDRIVE_USER_EMAIL}'s OneDrive.`);
  }

  cachedDriveItem = {
    driveId: exactMatch.parentReference.driveId,
    itemId: exactMatch.id,
  };
  return cachedDriveItem;
}

export function excelSerialToDateString(val: unknown): string {
  if (typeof val === "number" && val > 20000 && val < 80000) {
    const utcDays = Math.floor(val - 25569);
    const date = new Date(utcDays * 86400 * 1000);
    return date.toISOString().slice(0, 10);
  }
  return val == null ? "" : String(val);
}

function columnIndexToLetter(colIndex: number): string {
  let temp = colIndex;
  let letter = "";
  while (temp > 0) {
    const rem = (temp - 1) % 26;
    letter = String.fromCharCode(65 + rem) + letter;
    temp = Math.floor((temp - 1) / 26);
  }
  return letter;
}

export async function getTableRows(): Promise<{
  headers: string[];
  rows: Record<string, unknown>[];
  lastUsedRow: number;
}> {
  const token = await getGraphToken();
  const { driveId, itemId } = await resolveWorkbookIds(token);

  const wsUrl = `https://graph.microsoft.com/v1.0/drives/${driveId}/items/${itemId}/workbook/worksheets('${encodeURIComponent(
    EXCEL_SHEET_NAME
  )}')`;

  const res = await fetch(`${wsUrl}/usedRange?$select=values,rowCount,columnCount`, {
    headers: { Authorization: `Bearer ${token}` },
    cache: "no-store",
  });

  if (!res.ok) {
    throw new Error(`Worksheet read failed (${res.status}): ${await res.text()}`);
  }

  const json = await res.json();
  const allValues: unknown[][] = json.values || [];

  const headerRowIndex = 2; // Row 3 in Excel
  const rawHeaders = allValues[headerRowIndex] || [];
  const headers: string[] = rawHeaders.map((h, idx) =>
    h !== null && h !== undefined && String(h).trim() !== ""
      ? String(h)
      : `Column_${idx + 1}`
  );

  let lastNonEmptyRow = headerRowIndex + 1;
  const dataEntries: Record<string, unknown>[] = [];

  for (let r = headerRowIndex + 1; r < allValues.length; r++) {
    const rowCells = allValues[r] || [];
    const hasAnyValue = rowCells.some(
      (cell) => cell !== "" && cell !== null && cell !== undefined
    );
    if (hasAnyValue) {
      lastNonEmptyRow = r + 1;
      const obj: Record<string, unknown> = {};
      headers.forEach((h, idx) => {
        obj[h] = rowCells[idx] ?? "";
      });
      dataEntries.push(obj);
    }
  }

  return {
    headers,
    rows: dataEntries,
    lastUsedRow: lastNonEmptyRow,
  };
}

export async function appendRowsToTable(values2D: unknown[][]): Promise<void> {
  if (values2D.length === 0) return;

  const token = await getGraphToken();
  const { driveId, itemId } = await resolveWorkbookIds(token);
  const { headers, lastUsedRow } = await getTableRows();

  const wsUrl = `https://graph.microsoft.com/v1.0/drives/${driveId}/items/${itemId}/workbook/worksheets('${encodeURIComponent(
    EXCEL_SHEET_NAME
  )}')`;

  const startRow = Math.max(4, lastUsedRow + 1);
  const endRow = startRow + values2D.length - 1;
  const endColLetter = columnIndexToLetter(headers.length);
  const targetRange = `A${startRow}:${endColLetter}${endRow}`;

  const normalizedMatrix = values2D.map((row) =>
    headers.map((_, idx) => (idx < row.length ? row[idx] : ""))
  );

  for (let attempt = 1; attempt <= 3; attempt++) {
    const res = await fetch(`${wsUrl}/range(address='${targetRange}')`, {
      method: "PATCH",
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "application/json",
      },
      body: JSON.stringify({ values: normalizedMatrix }),
    });

    if (res.ok) return;

    if ((res.status === 423 || res.status === 429 || res.status >= 500) && attempt < 3) {
      await new Promise((r) => setTimeout(r, 1500 * attempt));
      continue;
    }

    throw new Error(`Range write failed (${res.status}) on ${targetRange}: ${await res.text()}`);
  }
}
