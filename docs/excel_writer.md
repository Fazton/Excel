# Excel Writer Documentation

## Overview

Excel Writer provides a fluent, chainable API to create and export spreadsheets with multiple sheets, styles, merged cells, auto-sizing columns, filters, properties, protections, and HTML-to-Excel conversion.

Supported formats: `xlsx`, `xls`, `csv`.

## Quick Start

```php
use Fazton\Excel;

$data = [
    ['Product', 'Price', 'Qty'],
    ['Laptop', 999.99, 10],
    ['Mouse', 29.99, 50]
];

Excel::create()
    ->setFileName('report.xlsx')
    ->applyStyle('A1:C1', ['font' => ['bold' => true]])
    ->autoSizeColumns()
    ->save();
```

## Methods

Below is the detailed API for the Writer with signatures, parameters, return types, and examples.

### create

- Signature: `create(): ExcelWriter`
- Description: Instantiate a writer and create an empty workbook with `Sheet1`.
- Returns: `ExcelWriter` (chainable)
- Example:
```php
$writer = Excel::create();
```

### setFileName

- Signature: `setFileName(string $fileName): ExcelWriter`
- Description: Set the output file name (and optionally format by extension).
- Returns: `ExcelWriter`
- Example:
```php
$writer->setFileName('inventory.xlsx');
```

### addSheet

- Signature: `addSheet(string $name): ExcelWriter`
- Description: Create a new sheet with a name and set it active.
- Returns: `ExcelWriter`
- Example:
```php
$writer->addSheet('Q1');
```

### renameSheet

- Signature: `renameSheet(int|string $indexOrName, string $newName): ExcelWriter`
- Description: Rename a sheet by index or current name.
- Returns: `ExcelWriter`

### setActiveSheet

- Signature: `setActiveSheet(int|string $indexOrName): ExcelWriter`
- Description: Set the active sheet to write into.
- Returns: `ExcelWriter`
- Example:
```php
$writer->setActiveSheet('Q1');
```

### writeData

- Signature: `writeData(array $rows, ?string $sheetName = null, bool $includeHeaders = true, array $options = []): ExcelWriter`
- Description: Append 2D array rows to the active or specified sheet.
- Returns: `ExcelWriter`
- Example:
```php
$writer->writeData([["SKU", "Stock"], ["A-101", 15]], includeHeaders: true, options: [
  'columnFormats' => ['B' => '#,##0']
]);
```

### setCell

- Signature: `setCell(string $cell, mixed $value, ?array $style = null): ExcelWriter`
- Description: Set a single cell's value and optional style.
- Returns: `ExcelWriter`
- Example:
```php
$writer->setCell('B2', 123.45, ['numberFormat' => ['formatCode' => '#,##0.00']]);
```

### applyStyle

- Signature: `applyStyle(string $range, array $style): ExcelWriter`
- Description: Apply styles to a range (font, fill, borders, alignment, number format).
- Returns: `ExcelWriter`
- Example:
```php
$writer->applyStyle('A1:C1', [
  'font' => ['bold' => true],
  'alignment' => ['horizontal' => 'center']
]);
```

### writeHtml

- Signature: `writeHtml(string $html, ?string $sheetName = null, array $options = []): ExcelWriter`
- Description: Convert basic HTML tables to Excel, preserving structure and inline styles.
- Returns: `ExcelWriter`
- Example:
```php
$html = '<table><tr><th>Name</th><th>Age</th></tr><tr><td>John</td><td>30</td></tr></table>';
$writer->writeHtml($html);
```
- Notes: Supports `colspan`, `rowspan`, inline `style`, borders, fills, alignment, and font weight.

### autoSizeColumns

- Signature: `autoSizeColumns(int $fromIndex = 1, ?int $toIndex = null, ?string $sheetName = null): ExcelWriter`
- Description: Auto-size columns from index range (e.g., 1 to 5) on a sheet.
- Returns: `ExcelWriter`

### mergeCells

- Signature: `mergeCells(string $range): ExcelWriter`
- Description: Merge a rectangular range (e.g., `A1:C1`, `A1:A3`).
- Returns: `ExcelWriter`

### setAutoFilter

- Signature: `setAutoFilter(string $range): ExcelWriter`
- Description: Enable Excel's auto filter on a header range.
- Returns: `ExcelWriter`

### setProperties

- Signature: `setProperties(array $properties): ExcelWriter`
- Description: Set document properties like `creator`, `title`, `subject`, etc.
- Returns: `ExcelWriter`
- Example:
```php
$writer->setProperties([
  'creator' => 'Data Team',
  'title' => 'Monthly Report'
]);
```

### protectSheet

- Signature: `protectSheet(?string $sheetName = null, ?string $password = null, array $options = []): ExcelWriter`
- Description: Protect a sheet with optional password and options.
- Returns: `ExcelWriter`

### protectWorkbook

- Signature: `protectWorkbook(?string $password = null): ExcelWriter`
- Description: Protect the workbook structure.
- Returns: `ExcelWriter`

### configureWriter

- Signature: `configureWriter(array $options): ExcelWriter`
- Description: Performance and export options (disk caching, CSV options, PDF options).
- Returns: `ExcelWriter`
- Example:
```php
$writer->configureWriter([
  'useDiskCaching' => true,
  'diskCachingDir' => sys_get_temp_dir().'/excel_cache',
  'preCalculateFormulas' => false
]);
```

### save

- Signature: `save(?string $filePath = null, string $format = 'Xlsx'): string`
- Description: Write file to disk in the specified format. Returns saved file path.
- Example:
```php
$writer->setFileName('export.xlsx')->save();
```

### download

- Signature: `download(string $fileName, string $format = 'Xlsx'): void`
- Description: Stream the file to the HTTP response for download.

### free

- Signature: `free(): void`
- Description: Release resources and free memory.

## Usage Examples

### Multi-sheet export with styling

```php
Excel::create()
  ->addSheet('Summary')
  ->writeData([["Metric","Value"],["Revenue", 123456.78]], 'Summary', true)
  ->addSheet('Details')
  ->setActiveSheet('Details')
  ->writeData([["SKU","Qty"],["A-10", 5],["B-20", 7]])
  ->applyStyle('A1:B1', ['font' => ['bold' => true]])
  ->autoSizeColumns()
  ->setFileName('multi.xlsx')
  ->save();
```

### HTML to Excel conversion

```php
$html = '<table border="1"><tr><th>Name</th><th>Score</th></tr><tr><td>Alice</td><td>95</td></tr></table>';
Excel::create()->writeHtml($html)->setFileName('html.xlsx')->save();
```

## Special Cases & Considerations

- Large datasets: Prefer writing in batches with `writeData` and enable `useDiskCaching`.
- Merged cells: Ensure ranges are valid rectangles; avoid overlapping merges.
- Number formats: Use `numberFormat.formatCode` to control formatting (`#,##0.00`, date formats, currency).
- CSV export: Configure delimiter, enclosure, escape, and line endings via `configureWriter`.
- PDF export: Requires `mpdf/mpdf`; set orientation and paper size.

## Integration Tips

- Database: Stream rows into `writeData` in chunks to reduce memory.
- Web: Use `download()` to send files directly to the client.
- Pipelines: Apply header styles and auto filters for better UX.