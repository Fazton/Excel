# Excel Reader Documentation

## Overview

Excel Reader provides a flexible API to read spreadsheets with column mapping, data type normalization, advanced start/stop filters, empty exclusion, multi-sheet access, iterators for large volumes, and utility helpers.

It also supports a basic write/export mode via `writeData`, `save`, and `download` for quick transformations.

## Quick Start

```php
use Fazton\Excel;

$reader = Excel::load('data.xlsx')
    ->skipHeader(true)
    ->setColumns(['Name', 'Email', 'Age']);

$rows = $reader->getData();
```

## Methods

### load

- Signature: `load(string $filePath): ExcelReader`
- Description: Load an Excel file from the given path.
- Returns: `ExcelReader`

### setFileName

- Signature: `setFileName(string $fileName): ExcelReader`
- Description: Set output file name when using write/export mode.
- Returns: `ExcelReader`

### setActiveSheet / setSheet

- Signature: `setActiveSheet(int|string $indexOrName): ExcelReader`
- Signature: `setSheet(int|string $indexOrName): ExcelReader`
- Description: Select which sheet to read or write.
- Returns: `ExcelReader`

### addSheet (write mode)

- Signature: `addSheet(string $name): ExcelReader`
- Description: Create a new sheet (write mode convenience).
- Returns: `ExcelReader`

### setColumns

- Signature: `setColumns(array $columns): ExcelReader`
- Description: Limit and map columns to read; order defines keys.
- Returns: `ExcelReader`
- Example:
```php
$reader->setColumns(['SKU', 'Qty', 'Price']);
```

### skipHeader

- Signature: `skipHeader(bool $skip = true): ExcelReader`
- Description: Treat the first row as header and skip from data output.
- Returns: `ExcelReader`

### startWhen / stopWhen

- Signature: `startWhen(string $column, mixed $value, string $operator = '='): ExcelReader`
- Signature: `stopWhen(string $column, mixed $value, string $operator = '='): ExcelReader`
- Description: Start or stop reading when a condition matches.
- Returns: `ExcelReader`
- Example:
```php
$reader->startWhen('Status', 'START')
       ->stopWhen('Status', 'END');
```

### excludeEmpty

- Signature: `excludeEmpty(bool $exclude = true): ExcelReader`
- Description: Skip rows where all selected columns are empty.
- Returns: `ExcelReader`

### getData

- Signature: `getData(): array`
- Description: Return the full dataset (or limited number of rows).

### eachRow

- Signature: `eachRow(callable $callback): void`
- Description: Iterate row-by-row with constant memory.
- Example:
```php
$reader->eachRow(function(array $row, int $index) {
    // Process row
});
```

### chunk

- Signature: `chunk(int $size, callable $callback): void`
- Description: Process rows in chunks to optimize memory and throughput.
- Example:
```php
$reader->chunk(500, function(array $chunk, int $chunkIndex) {
    // Batch insert / stream processing
});
```

### getSheetNames / getSheetCount

- Signature: `getSheetNames(): array`
- Signature: `getSheetCount(): int`
- Description: Inspect workbook structure.

### unmergeAllCells

- Signature: `unmergeAllCells(): ExcelReader`
- Description: Unmerge all merged cells in the active sheet and return the reader for chaining.

### getRowCount / getColumnCount

- Signature: `getRowCount(?string $sheetName = null): int`
- Signature: `getColumnCount(?string $sheetName = null): int`
- Description: Return row/column counts for the active or specified sheet.

### writeData / save / download (write mode)

- Signatures:
  - `writeData(array $rows, ?string $sheetName = null, bool $includeHeaders = true): ExcelReader`
  - `save(string $filePath, string $format = 'Xlsx'): bool`
  - `download(string $fileName, string $format = 'Xlsx'): void`
- Description: Convenience methods to export data after reading/transformation.

### free

- Signature: `free(): void`
- Description: Release resources and free memory.

## Usage Examples

### Read specific columns with header skip

```php
$rows = Excel::load('customers.xlsx')
  ->skipHeader(true)
  ->setColumns(['Name', 'Email'])
  ->getData();
```

### Use start/stop filters and exclude empty rows

```php
$reader = Excel::load('log.xlsx')
  ->startWhen(fn($row) => ($row['Marker'] ?? '') === 'BEGIN')
  ->stopWhen(fn($row) => ($row['Marker'] ?? '') === 'FINISH')
  ->excludeEmpty(true);

$reader->eachRow(function($row) {
  // Handle meaningful rows only
});
```

### Chunk processing for large files

```php
Excel::load('big.xlsx')->skipHeader(true)->chunk(1000, function($chunk, $i) {
  // Persist chunk to DB
});
```

### Multi-sheet reading

```php
$reader = Excel::load('multi.xlsx');
$names = $reader->getSheetNames();

foreach ($names as $name) {
  $reader->setSheet($name);
  $data = $reader->skipHeader(true)->getData();
  // Combine or route per sheet
}
```

### Unmerge all cells before reading

```php
Excel::load('merged.xlsx')->unmergeAllCells()->skipHeader(true)->getData();
```

## Special Cases & Considerations

- Headers: Use `skipHeader(true)` and map with `setColumns` for clean keys.
- Data types: Numbers/dates may be normalized; apply explicit parsing if required.
- Empty rows: `excludeEmpty(true)` helps avoid noise in datasets.
- Large volumes: Prefer `eachRow` or `chunk` to minimize memory usage.
- Merged cells: Reading merged regions can be ambiguous; call `unmergeAllCells()`.

## Integration Tips

- Database import: Use `chunk` with transactions or bulk loaders.
- API streaming: Process `eachRow` and POST to endpoints with backoff.
- Transform then export: After reading and transforming, use `writeData` + `save`.