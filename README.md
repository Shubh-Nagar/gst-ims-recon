# GST IMS Reconciliation Software

Reconcile your **Purchase Register** with **IMS (Invoice Management System)** data downloaded from the GST Portal.

## Features

- Upload Purchase Register & IMS data (Excel / CSV)
- Auto-detection of column mappings
- Reconciliation with ±₹10 tolerance
- Actions: Accept, Pending, Reject, No Action
- Dashboard with charts (Match Status, ITC Analysis, Supplier Summary)
- Multi-sheet Excel export (Summary + per-action sheets)

## Getting Started

### Prerequisites
- Node.js v18+ → https://nodejs.org

### Install & Run

```bash
npm install
npm run dev
```

Open your browser at: **http://localhost:5173**

### Build for Production

```bash
npm run build
```

Output will be in the `dist/` folder.

## How to Use

1. **Upload Files** — Upload your Purchase Register and IMS data file
2. **Map Columns** — Verify/adjust auto-detected column mappings
3. **Run Reconciliation** — Click "Run Reconciliation"
4. **Review Results** — Set actions (Accept / Pending / Reject / No Action) per invoice
5. **Export** — Download multi-sheet Excel report

## Match Logic

| Scenario | Status | Suggested Action |
|---|---|---|
| In both, amounts match (±₹10) | Matched | Accept |
| In both, amounts differ | Mismatch | Pending |
| In IMS only | Not in PR | Pending |
| In PR only | Not in IMS | Follow Up |

## Tech Stack

- React 18 + Vite 5
- Recharts (dashboard charts)
- SheetJS / xlsx (Excel read/write)

---

> ⚠️ Always verify reconciliation results with your CA / GST consultant before submitting actions on the GST Portal.
