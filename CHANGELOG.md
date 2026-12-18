# Changelog

All notable changes to Exported are documented in this file.

## [1.0.0] - 2026-12-18

### Added
- Browser-local OOXML `.xlsx` and RFC-4180 `.csv`/`.tsv` parsing via Web Workers (`fflate`, `fast-xml-parser`) with zero server uploads.
- Safe recursive-descent Excel formula evaluator supporting math, logic (`IF`, `AND`, `OR`, `NOT`), `WEEKDAY`, `TIME`, `DATE`, `TEXT`, `SUMIF`, `COUNTIF`, text functions, cross-sheet references, and cycle/error detection (`#DIV/0!`, `#REF!`, `#NAME?`).
- Full OOXML fidelity: XML entity decoding (`&#10;`, `_x000D_`), time-only `h:mm` formatting, Indonesian `[$-421]` and English locale dates, `<conditionalFormatting>` with `<dxfs>`, merged cell perimeter borders, double borders, and embedded drawings/images with `<a:srcRect>` cropping (`OffscreenCanvas` + HTML Canvas fallback).
- Single-source-of-truth proportional zero-overlap layout engine (`Fit Columns`, `Auto Content`, `Fit 1 Page`, `Tile Actual` with repeating header rows and repeating left ID columns) paired with `jsPDF` vector PDF rendering, multi-file merge, and batch ZIP export.
- Responsive Print Studio UI (Desktop + Mobile) with live paper preview, zoom & scale adjust slider, sheet tab switcher, column visibility toggles, Light/Dark studio themes with persistence, `Reset to Smart Fit`, Smart Layout Advisor, Formula Error Audit, and Numeric Column Analytics.
- Cross-platform launcher scripts (`start.sh`, `start.bat`, `start.ps1`), 6 Vitest test suites, and GitHub Actions CI.
