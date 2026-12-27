# Excel Sheet Analysis

A responsive web application for analyzing Excel and CSV spreadsheets. Upload a file, review descriptive statistics, visualize data with interactive charts, and export reports.

## Features
- Upload .xlsx, .xls, and .csv files using drag-and-drop or file picker.
- Automatic numeric and categorical column detection.
- Dataset overview: rows, columns, numeric columns, and missing cells.
- Numeric statistics: count, average, median, minimum, and maximum.
- Interactive bar, line, and pie charts.
- Export analyzed data to Excel and CSV.
- Generate a PDF summary report.
- Built-in sample sales dataset.
- Responsive interface.

## Tech stack
- React + TypeScript
- Vite
- SheetJS (xlsx) and Papa Parse
- Recharts
- jsPDF
- Lucide React

## Run locally
Requires Node.js 18+ and npm.

    npm install
    npm run dev

Open the local URL shown by Vite (usually http://localhost:5173).

## Production build
    npm run build
    npm run preview

## Privacy
Spreadsheet files are parsed in the browser and are not sent to an application server by this demo. Avoid uploading confidential company data to public demos.

## Limitations
- Excel import currently reads the first worksheet only.
- Very large workbooks may use significant browser memory.
- Automated tests and multi-worksheet selection are not included yet.

## Project note
This is a portfolio reconstruction based on a screen recording, not the original company source code. Publish only if you have permission to share this reconstruction and have removed any proprietary company information.
