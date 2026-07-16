# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/) and the project follows
[semver](https://semver.org/).

## [0.1.0] — unreleased

Initial release.

- Read and write xlsx/xlsm (macro blobs preserved, never executed)
- All cell value types: strings (shared, deduplicated), numbers, booleans,
  dates (1900 system incl. the historical leap-year quirk, plus 1904 mode),
  errors, formulas
- Plain-object cell styles with full TypeScript inference: font, fill,
  border, alignment, number formats (built-in and custom)
- Worksheet features: merges, column widths/row heights, freeze panes,
  gridlines, tab color, autofilter (+ value criteria), data validation,
  hyperlinks (external/internal, tooltips), cell notes, conditional
  formatting, tables, sheet/workbook protection, page setup, defined names
- Streaming read (`openWorkbookStream`) and write (`StreamingWorkbookWriter`)
  with O(row) memory
- Own XML parser (single runtime dependency: fflate); DOCTYPE rejected by
  design, byte-exact streaming decode
