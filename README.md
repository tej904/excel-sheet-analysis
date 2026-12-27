# Excel Sheet Analysis

A client-side spreadsheet analytics application built with React, TypeScript and Vite. Import CSV or Excel files, inspect descriptive statistics, explore records, create charts and export reports.

## Features

- Drag-and-drop or file-picker import for CSV, XLS and XLSX files.
- Client-side parsing: spreadsheet contents are not uploaded to an application server.
- File checks for supported extensions, empty files and a 10 MB upload limit.
- Automatic numeric-column detection and descriptive statistics (count, mean, median, minimum and maximum).
- Dataset overview including row/column counts and missing-cell count.
- Data explorer with cross-column search, column sorting and pagination.
- Interactive bar, line and pie charts.
- Export source data to Excel and CSV, or generate a PDF summary.
- Responsive layout and sample data for trying the app without a file.

## Tech stack

- React 18 and TypeScript
- Vite 6
- SheetJS (xlsx) and Papa Parse for spreadsheet parsing
- Recharts for visualizations
- jsPDF and jspdf-autotable for PDF reports
- Lucide React icons

## Run locally

Requires Node.js 18 or newer.

```bash
npm install
npm run dev
```

Open the local URL printed by Vite (normally http://localhost:5173).

## Production build

```bash
npm run build
npm run preview
```

## Data handling and limitations

- Files are parsed in the browser; this demo has no backend and does not persist uploaded data.
- Excel import currently reads the first worksheet only.
- Uploads are limited to 10 MB and 100,000 rows to reduce browser-memory issues. Actual capacity depends on the device and workbook complexity.
- Do not use public demos with confidential or personally identifiable business data.
- The project currently has no authentication, cloud storage or automated test suite. These are future improvements, not implemented features.

## Project note

This is a portfolio reconstruction based on a screen recording, not the original company source code. Publish only if you have permission to share this reconstruction and have removed all proprietary company information.
