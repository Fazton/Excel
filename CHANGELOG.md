# Changelog

All versions follow Semantic Versioning (SemVer).

## [0.1.0] - 2025-10-29
- First public release.
- Facade `Fazton\Excel` for create and load.
- `ExcelWriter`: multi-sheets, styles, number formats, HTML to Excel, workbook protection, export to `Xlsx/Xls/Csv/Html/Pdf`.
- `ExcelReader`: efficient reading, column mapping, `start/stop` filters, `chunk`, count rows/columns, `unmergeAllCells`.
- Practical examples in `examples/01..07`.
- Unit test suite.

## [0.1.1] - 2025-10-29
- New `renameSheet` method to avoid `Sheet1` when explicit names are used.
- Example 07 improvement: save retry when file is locked.

[0.1.0]: https://github.com/fazton/excel/releases/tag/v0.1.0
[0.1.1]: https://github.com/fazton/excel/releases/tag/v0.1.1