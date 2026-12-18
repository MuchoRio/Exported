# Exported

Browser-local **XLSX, CSV, and TSV to Vector PDF Print Studio**. Converts spreadsheets into crisp, selectable vector PDFs with proportional zero-overlap fitting, uncached Excel formula evaluation, conditional formatting, embedded image/signature cropping, pre-export error auditing, and real-time paginated paper preview.

## Features

- **100% Client-Side Privacy**: Zero server uploads; `.xlsx` archives and PDFs are processed locally via Web Workers (`fflate`, `fast-xml-parser`, `jsPDF`).
- **OOXML Fidelity**: Preserves Excel borders (including double and merged perimeter borders), fills, `<conditionalFormatting>` rules, Indonesian/English date & time-only (`h:mm`) formats, multi-line strings, and embedded drawings/logos/signatures with `<a:srcRect>` cropping.
- **4 Responsive Scaling Modes**: `Fit Columns`, `Auto Content`, `Fit 1 Page`, and `Tile Actual` (with repeating header rows and repeating left ID columns), plus a `60%-120%` Scale Adjust slider.
- **Smart Responsive Advisor**: Automatically recommends optimal paper size (`A4`, `A3`, `Letter`, `Legal`, `F4`, `Tabloid`), orientation (`Portrait` / `Landscape`), and fit mode per sheet, with one-click `Reset to Smart Fit`.
- **Formula Evaluator & Error Audit**: Evaluates uncached formulas (`SUM`, `AVERAGE`, `IF`, `AND`, `OR`, `WEEKDAY`, `TIME`, `DATE`, `TEXT`, `ROUND`, `COUNTIF`, `SUMIF`, text functions, cross-sheet references) and flags `#DIV/0!`, `#REF!`, `#VALUE!`, `#NAME?` before export.
- **Column & Sheet Filtering**: Select individual sheets, define custom print areas (`A1:G25`), toggle specific columns off, switch Light/Dark studio themes, add diagonal watermarks, or export multi-file merged PDFs / ZIP bundles.

## Quick Start (macOS, Linux, Windows)

### macOS / Linux
```bash
./start.sh
```

### Windows (PowerShell or CMD)
```powershell
.\start.ps1
```
Or double-click `start.bat`.

### Manual Commands
```bash
npm install
npm run dev
npm run typecheck
npm test
npm run build
```

## Ask Your AI Agent to Apply It

- **EN**: "Inspect https://github.com/MuchoRio/Exported and adapt or integrate its pure TypeScript XLSX-to-PDF layout and rendering engines into my project."
- **ID**: "Tolong pelajari https://github.com/MuchoRio/Exported dan terapkan arsitektur engine XLSX-to-PDF serta UI Print Studio-nya ke project saya."
