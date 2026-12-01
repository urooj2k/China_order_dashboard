# China Order Master Explorer

An automated purchasing & order-tracking web dashboard built to streamline procurement workflows for the **Purchasing Team**. It connects to the live **China Order Master** workbook (`Main Sheet`) via Microsoft Graph API, supports single and bulk CSV/Excel PO imports, auto-refreshes whenever new data entries occur, and includes an **email alert & manager approval verification step** so entries are only treated as verified once approved.

<img width="959" height="532" alt="01_China_master" src="https://github.com/user-attachments/assets/387e7b5e-f8d9-4808-a3db-d06b454f539f" />
<img width="959" height="530" alt="02_China_master" src="https://github.com/user-attachments/assets/209118f8-28cc-498c-b31b-7ea1872eb771" />


## Overview & Purpose

Tracking Purchase Orders (POs), Proforma Invoices (PIs), SKUs, factory allocations, order quantities, and invoice values across spreadsheets can quickly become slow and error-prone. **China Order Master Explorer** gives the purchasing team a single, fast, filterable view with:

- **Automated Data Entry & Bulk CSV/Excel Imports:** Streamlines adding individual POs or bulk-uploading multiple CSV/Excel files with instant preview, quantity/value calculation, and template support.
- **Live Auto-Refresh on New Entries:** Automatically syncs and updates the dashboard view and KPI metrics whenever new entries are added or the source workbook updates—without needing manual page reloads.
- **Purchasing Team Productivity:** Instant search across PO, PI, SKU, and Factory; one-click factory filter pills; multi-criteria filtering (FY, Factory, Order Type, Miraggio Status, QTY range, Order Date range); column visibility controls; sorting; and one-click Copy / CSV / Excel (`.xlsx`) export.
- **Email Alert & Manager Approval Verification:** Triggers an email notification alert on new/bulk PO submissions so **managers can review and approve entries before they are marked verified**, keeping procurement data controlled and auditable.

## Workflow & Verification Architecture

1. **Entry / Bulk Import:** A team member adds a single PO or uploads one or more `.csv` / `.xlsx` files through the dashboard.
2. **Live Dashboard & KPI Update:** New rows and totals reflect immediately in the explorer interface alongside live data synced from the SharePoint Excel workbook (`Main Sheet`).
3. **Email Alert & Manager Approval:** An automated email alert is sent to purchasing managers with the submitted PO details so entries are only considered **verified** once approved by a manager.
4. **Auto-Sync & Export:** The dashboard auto-refreshes on updates and lets the purchasing team export filtered datasets to `.xlsx` or `.csv` anytime.

## Tech Stack

- **Frontend & UI:** Next.js (App Router), React, TypeScript, JavaScript
- **Spreadsheet & Data Parsing:** SheetJS (`xlsx`) for `.xlsx` / `.csv` parsing, template generation, and export
- **API & Cloud Integration:** REST API routes (`/api/dashboard`, `/api/upload`), Microsoft Graph API, Microsoft Entra ID (Azure App Registration)
- **Workflow & Alerts:** Automated email alert & manager approval workflow
- **Hosting & Deployment:** GitHub & Vercel (continuous deployment from `main`)

## Project Structure

- `app/page.tsx` — Main interactive dashboard, bulk CSV/Excel uploader, single PO form, filters, sorting, and export controls
- `app/api/dashboard/route.ts` — Fetches and normalizes order rows, KPIs, and factory/order-type aggregations
- `app/api/upload/route.ts` — Handles incoming single/bulk PO payloads and integration endpoints
- `lib/graphExcel.ts` — Microsoft Graph authentication and workbook/worksheet helpers (`Main Sheet`)

## Environment Variables (Vercel)

Configure the following environment variables in **Vercel → Project Settings → Environment Variables**:

- `AZURE_TENANT_ID` — Microsoft Entra ID Tenant ID
- `AZURE_CLIENT_ID` — Azure App Registration Client ID
- `AZURE_CLIENT_SECRET` — Azure App Registration Client Secret
- `ONEDRIVE_USER_EMAIL` — Source workbook owner account email
- `EXCEL_FILE_NAME` — Target workbook name (e.g., `China Order Master Sheet Final (New).xlsx`)
- `EXCEL_SHEET_NAME` — Target worksheet tab name (`Main Sheet`)
