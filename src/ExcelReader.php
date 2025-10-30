<?php

declare(strict_types=1);

namespace Fazton;

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PhpOffice\PhpSpreadsheet\Reader\Xlsx as XlsxReader;
use PhpOffice\PhpSpreadsheet\Reader\Xls as XlsReader;
use PhpOffice\PhpSpreadsheet\Reader\Csv as CsvReader;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx as XlsxWriter;
use PhpOffice\PhpSpreadsheet\Writer\Xls as XlsWriter;
use PhpOffice\PhpSpreadsheet\Writer\Csv as CsvWriter;
use PhpOffice\PhpSpreadsheet\Writer\Html as HtmlWriter;
use PhpOffice\PhpSpreadsheet\Writer\Pdf\Mpdf as PdfWriter;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\Shared\Date as ExcelDate;

/**
 * Class Excel
 *
 * Elegant wrapper over phpoffice/phpspreadsheet optimized for memory-efficient operations.
 * Supports lazy loading for reading, iterators for processing, and convenient write/export methods.
 */
class ExcelReader
{
    /** @var Spreadsheet|null */
    private ?Spreadsheet $spreadsheet = null;

    /** @var string|null */
    private readonly ?string $filePath;

    /** @var array<string, array{name:string,type?:string,format?:string}> */
    private array $columns = [];

    /** @var bool */
    private bool $skipHeader = false;

    /** @var array{column?:string,value?:mixed,operator?:string} */
    private array $startCondition = [];

    /** @var array{column?:string,value?:mixed,operator?:string} */
    private array $stopCondition = [];

    /** @var bool */
    private bool $excludeEmpty = false;

    /** @var string[] */
    private array $emptyChars = [];

    /** @var string|null */
    private ?string $fileName = null;

    /** @var 'read'|'write' */
    private string $mode = 'read';

    /**
     * Private constructor to enforce factory methods.
     *
     * @param string|null $filePath Path to the Excel file for reading.
     */
    public function __construct(?string $filePath = null)
    {
        $this->filePath = $filePath;
    }

    /**
     * Load an existing file in read mode with lazy initialization.
     *
     * @param string $filePath
     * @return self
     */
    public static function load(string $filePath): static
    {
        if (!is_file($filePath)) {
            throw new ExcelException("File not found: {$filePath}");
        }
        $excel = new static($filePath);
        $excel->mode = 'read';
        return $excel;
    }

    /**
     * Create a new empty workbook in write mode.
     *
     * @return self
     */
    public static function create(): static
    {
        $excel = new static();
        $excel->mode = 'write';
        $excel->spreadsheet = new Spreadsheet();
        // Create with a default active sheet
        $excel->spreadsheet->getActiveSheet()->setTitle('Sheet1');
        return $excel;
    }

    /**
     * Set or change the active sheet for writing.
     *
     * @param string|int $sheetNameOrIndex
     * @return self
     */
    public function setActiveSheet(string|int $sheetNameOrIndex): self
    {
        $this->ensureSpreadsheetIsLoaded();
        $sheet = $this->getSheetByNameOrIndex($sheetNameOrIndex);
        $this->spreadsheet?->setActiveSheetIndex($sheet->getParent()->getIndex($sheet));
        return $this;
    }

    /**
     * Add a new sheet to the workbook.
     *
     * @param string $name
     * @return self
     */
    public function addSheet(string $name): self
    {
        $this->ensureSpreadsheetIsLoaded();
        $sheet = new Worksheet($this->spreadsheet, $name);
        $this->spreadsheet?->addSheet($sheet);
        $this->spreadsheet?->setActiveSheetIndexByName($name);
        return $this;
    }

    /**
     * Write data to a sheet.
     * Accepts an array of rows (each row can be a numeric-indexed array or associative array).
     * If includeHeaders=true and rows are associative, header row will be generated from array keys.
     * If includeHeaders=true and rows are numeric arrays, the first provided row is considered header.
     *
     * @param array $data
     * @param string|null $sheetName
     * @param bool $includeHeaders
     * @return self
     */
    public function writeData(array $data, ?string $sheetName = null, bool $includeHeaders = true): self
    {
        $this->ensureSpreadsheetIsLoaded();
        if ($this->mode !== 'write') {
            throw new ExcelException('writeData is only available in write mode.');
        }
        $sheet = $sheetName !== null
            ? $this->getSheetByNameOrIndex($sheetName)
            : $this->spreadsheet?->getActiveSheet();

        if ($sheet === null) {
            throw new ExcelException('Active sheet is not available.');
        }

        $rowIndex = 1;
        if ($includeHeaders && !empty($data)) {
            $firstRow = $data[0];
            if (self::isAssocArray($firstRow)) {
                $headers = array_keys($firstRow);
                foreach ($headers as $colIndex => $header) {
                    $col = Coordinate::stringFromColumnIndex($colIndex + 1);
                    $sheet->setCellValue($col . $rowIndex, (string)$header);
                }
                $rowIndex++;
                foreach ($data as $row) {
                    $values = array_values($row);
                    foreach ($values as $colIndex => $value) {
                        $col = Coordinate::stringFromColumnIndex($colIndex + 1);
                        $sheet->setCellValue($col . $rowIndex, $value);
                    }
                    $rowIndex++;
                }
            } else {
                // numeric arrays: first row is header, write as-is
                foreach ($firstRow as $colIndex => $value) {
                    $col = Coordinate::stringFromColumnIndex($colIndex + 1);
                    $sheet->setCellValue($col . $rowIndex, $value);
                }
                $rowIndex++;
                foreach (array_slice($data, 1) as $row) {
                    foreach ($row as $colIndex => $value) {
                        $col = Coordinate::stringFromColumnIndex($colIndex + 1);
                        $sheet->setCellValue($col . $rowIndex, $value);
                    }
                    $rowIndex++;
                }
            }
        } else {
            foreach ($data as $row) {
                $values = self::isAssocArray($row) ? array_values($row) : $row;
                foreach ($values as $colIndex => $value) {
                    $col = Coordinate::stringFromColumnIndex($colIndex + 1);
                    $sheet->setCellValue($col . $rowIndex, $value);
                }
                $rowIndex++;
            }
        }

        return $this;
    }

    /**
     * Save the workbook to a file in the specified format.
     *
     * @param string $filePath
     * @param string $format Supported: 'Xlsx', 'Xls', 'Csv', 'Html', 'Pdf'
     * @return bool
     */
    public function save(string $filePath, string $format = 'Xlsx'): bool
    {
        $this->ensureSpreadsheetIsLoaded();
        if ($this->mode !== 'write') {
            throw new ExcelException('save is only available in write mode.');
        }
        $writer = $this->createWriter($format);
        $writer->save($filePath);
        return true;
    }

    /**
     * Force download of the generated file.
     *
     * @param string $filename
     * @param string $format
     * @return void
     */
    public function download(string $filename, string $format = 'Xlsx'): void
    {
        $this->ensureSpreadsheetIsLoaded();
        if ($this->mode !== 'write') {
            throw new ExcelException('download is only available in write mode.');
        }
        $this->fileName = $filename;
        $writer = $this->createWriter($format);

        $contentType = match (strtolower($format)) {
            'xlsx' => 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            'xls' => 'application/vnd.ms-excel',
            'csv' => 'text/csv',
            'html' => 'text/html',
            'pdf' => 'application/pdf',
            default => 'application/octet-stream',
        };

        header('Content-Type: ' . $contentType);
        header('Content-Disposition: attachment; filename="' . $filename . '"');
        header('Cache-Control: max-age=0');
        $writer->save('php://output');
    }

    /**
     * Set export file name.
     *
     * @param string $name
     * @return self
     */
    public function setFileName(string $name): self
    {
        $this->fileName = $name;
        return $this;
    }

    /**
     * Configure column mapping.
     * Keys are column letters (A, B, C...), values can be string names or arrays with name/type/format.
     *
     * @param array $columns
     * @return self
     */
    public function setColumns(array $columns): self
    {
        $normalized = [];
        foreach ($columns as $letter => $config) {
            $letter = strtoupper(trim((string)$letter));
            if (!preg_match('/^[A-Z]+$/', $letter)) {
                throw new ExcelException("Invalid column letter: {$letter}");
            }
            if (is_string($config)) {
                $normalized[$letter] = ['name' => $config];
            } elseif (is_array($config) && isset($config['name']) && is_string($config['name'])) {
                $item = ['name' => $config['name']];
                if (isset($config['type'])) {
                    $item['type'] = (string)$config['type'];
                }
                if (isset($config['format'])) {
                    $item['format'] = (string)$config['format'];
                }
                $normalized[$letter] = $item;
            } else {
                throw new ExcelException('Invalid column configuration for ' . $letter);
            }
        }
        $this->columns = $normalized;
        return $this;
    }

    /**
     * Skip the first row (header) when reading.
     *
     * @param bool $skip
     * @return self
     */
    public function skipHeader(bool $skip = true): self
    {
        $this->skipHeader = $skip;
        return $this;
    }

    /**
     * Start reading when a column meets the condition.
     * Operators: '=', '!=', 'contains', 'starts_with', 'ends_with', 'regex'.
     *
     * @param string $column Letter or mapped name
     * @param mixed $value
     * @param string $operator
     * @return self
     */
    public function startWhen(string $column, mixed $value, string $operator = '='): self
    {
        $this->startCondition = ['column' => $column, 'value' => $value, 'operator' => $operator];
        return $this;
    }

    /**
     * Stop reading when a column meets the condition.
     * Operators: '=', '!=', 'contains', 'starts_with', 'ends_with', 'regex'.
     *
     * @param string $column Letter or mapped name
     * @param mixed $value
     * @param string $operator
     * @return self
     */
    public function stopWhen(string $column, mixed $value, string $operator = '='): self
    {
        $this->stopCondition = ['column' => $column, 'value' => $value, 'operator' => $operator];
        return $this;
    }

    /**
     * Exclude empty rows (considering additional characters as empty).
     *
     * @param bool $exclude
     * @param array $additionalChars
     * @return self
     */
    public function excludeEmpty(bool $exclude = true, array $additionalChars = []): self
    {
        $this->excludeEmpty = $exclude;
        $this->emptyChars = array_map(static fn($c) => (string)$c, $additionalChars);
        return $this;
    }

    /**
     * Select specific sheet by name or index for reading.
     *
     * @param string|int $sheetNameOrIndex
     * @return self
     */
    public function setSheet(string|int $sheetNameOrIndex): self
    {
        $this->ensureSpreadsheetIsLoaded();
        $sheet = $this->getSheetByNameOrIndex($sheetNameOrIndex);
        $this->spreadsheet?->setActiveSheetIndex($sheet->getParent()->getIndex($sheet));
        return $this;
    }

    /**
     * Get all processed rows according to configuration.
     * If columns not configured, returns arrays with keys: A, B, C...
     * If columns configured, returns with mapped names.
     *
     * @return array<int,array<string,mixed>>
     */
    public function getData(): array
    {
        $result = [];
        $this->eachRow(function (array $row) use (&$result): void {
            $result[] = $row;
        });
        return $result;
    }

    /**
     * Iterate row by row applying callback (memory efficient).
     *
     * @param callable $callback Receives processed row array
     * @return void
     */
    public function eachRow(callable $callback): void
    {
        $this->ensureSpreadsheetIsLoaded();
        $sheet = $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('No active sheet available.');
        }
        // Validate configured columns once before iteration
        $this->validateConfiguredColumnsExist($sheet);

        $rowIterator = $sheet->getRowIterator();
        $started = empty($this->startCondition);
        $rowNumber = 0;

        foreach ($rowIterator as $row) {
            $rowNumber++;
            if ($this->skipHeader && $rowNumber === 1) {
                continue;
            }

            $cellIterator = $row->getCellIterator();
            $cellIterator->setIterateOnlyExistingCells(false);

            $raw = [];
            foreach ($cellIterator as $cell) {
                $coord = $cell->getColumn();
                $raw[$coord] = $cell->getValue();
            }

            if (!$started) {
                $colLetter = $this->resolveColumnLetter($this->startCondition['column'] ?? '');
                $colValue = $raw[$colLetter] ?? null;
                if ($this->matchesCondition($colValue, $this->startCondition['value'] ?? null, (string)($this->startCondition['operator'] ?? '='))) {
                    $started = true;
                } else {
                    continue;
                }
            }

            if (!empty($this->stopCondition)) {
                $colLetterStop = $this->resolveColumnLetter($this->stopCondition['column'] ?? '');
                $colValueStop = $raw[$colLetterStop] ?? null;
                if ($this->matchesCondition($colValueStop, $this->stopCondition['value'] ?? null, (string)($this->stopCondition['operator'] ?? '='))) {
                    break;
                }
            }

            $processed = $this->processRow($raw);
            if ($this->excludeEmpty && $this->isRowEmpty($processed)) {
                continue;
            }
            $callback($processed);
        }
    }

    /**
     * Process in batches of N rows.
     *
     * @param int $size
     * @param callable $callback Receives array of N rows
     * @return void
     */
    public function chunk(int $size, callable $callback): void
    {
        if ($size <= 0) {
            throw new ExcelException('Chunk size must be a positive integer.');
        }
        $buffer = [];
        $this->eachRow(function (array $row) use (&$buffer, $size, $callback): void {
            $buffer[] = $row;
            if (count($buffer) >= $size) {
                $callback($buffer);
                $buffer = [];
            }
        });
        if (!empty($buffer)) {
            $callback($buffer);
        }
    }

    /**
     * Returns names of all sheets.
     *
     * @return array<int,string>
     */
    public function getSheetNames(): array
    {
        $this->ensureSpreadsheetIsLoaded();
        return $this->spreadsheet?->getSheetNames() ?? [];
    }

    /**
     * Returns number of sheets.
     *
     * @return int
     */
    public function getSheetCount(): int
    {
        $this->ensureSpreadsheetIsLoaded();
        return $this->spreadsheet?->getSheetCount() ?? 0;
    }

    /**
     * Unmerge all merged cells in the active sheet.
     *
     * @return self
     */
    public function unmergeAllCells(): self
    {
        $this->ensureSpreadsheetIsLoaded();
        $sheet = $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('No active sheet available.');
        }
        foreach ($sheet->getMergeCells() as $mergedRange) {
            $sheet->unmergeCells($mergedRange);
        }
        return $this;
    }

    /**
     * Gets total rows in a sheet.
     *
     * @param string|null $sheetName
     * @return int
     */
    public function getRowCount(?string $sheetName = null): int
    {
        $this->ensureSpreadsheetIsLoaded();
        $sheet = $sheetName !== null ? $this->getSheetByNameOrIndex($sheetName) : $this->spreadsheet?->getActiveSheet();
        return $sheet?->getHighestRow() ?? 0;
    }

    /**
     * Gets total columns in a sheet.
     *
     * @param string|null $sheetName
     * @return int
     */
    public function getColumnCount(?string $sheetName = null): int
    {
        $this->ensureSpreadsheetIsLoaded();
        $sheet = $sheetName !== null ? $this->getSheetByNameOrIndex($sheetName) : $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            return 0;
        }
        $highestColumn = $sheet->getHighestColumn();
        return Coordinate::columnIndexFromString($highestColumn);
    }

    /**
     * Manually release resources and memory.
     *
     * @return void
     */
    public function free(): void
    {
        if ($this->spreadsheet !== null) {
            $this->spreadsheet->disconnectWorksheets();
        }
        $this->spreadsheet = null;
    }

    /**
     * Ensure spreadsheet is loaded (lazy) for reading or already present for writing.
     *
     * @return void
     */
    private function ensureSpreadsheetIsLoaded(): void
    {
        if ($this->spreadsheet instanceof Spreadsheet) {
            return;
        }
        if ($this->mode === 'write') {
            // Should be created eagerly in create()
            $this->spreadsheet = new Spreadsheet();
            return;
        }
        if ($this->filePath === null) {
            throw new ExcelException('No file path set for reading.');
        }
        $reader = $this->createReaderForFile($this->filePath);
        // Optimize for reading: only values, ignore styles and formulas
        if (method_exists($reader, 'setReadDataOnly')) {
            $reader->setReadDataOnly(true);
        }
        $this->spreadsheet = $reader->load($this->filePath);
    }

    /**
     * Validate configured columns exist within the active sheet.
     * Throws ExcelException if a configured column letter exceeds sheet bounds.
     *
     * @param Worksheet $sheet
     * @return void
     */
    private function validateConfiguredColumnsExist(Worksheet $sheet): void
    {
        if (empty($this->columns)) {
            return;
        }
        $highestColumnIndex = Coordinate::columnIndexFromString($sheet->getHighestColumn());
        foreach (array_keys($this->columns) as $letter) {
            $index = Coordinate::columnIndexFromString($letter);
            if ($index > $highestColumnIndex) {
                throw new ExcelException('Configured column not present in sheet: ' . $letter);
            }
        }
    }

    /**
     * Create appropriate reader based on file extension.
     *
     * @param string $filePath
     * @return XlsxReader|XlsReader|CsvReader
     */
    private function createReaderForFile(string $filePath): XlsxReader|XlsReader|CsvReader
    {
        $ext = strtolower(pathinfo($filePath, PATHINFO_EXTENSION));
        return match ($ext) {
            'xlsx' => new XlsxReader(),
            'xls' => new XlsReader(),
            'csv' => (function () {
                $csv = new CsvReader();
                $csv->setDelimiter(',');
                $csv->setEnclosure('"');
                $csv->setSheetIndex(0);
                return $csv;
            })(),
            default => throw new ExcelException('Unsupported file type: ' . $ext),
        };
    }

    /**
     * Create appropriate writer based on format.
     *
     * @param string $format
     * @return XlsxWriter|XlsWriter|CsvWriter|HtmlWriter|PdfWriter
     */
    private function createWriter(string $format): XlsxWriter|XlsWriter|CsvWriter|HtmlWriter|PdfWriter
    {
        $this->ensureSpreadsheetIsLoaded();
        $fmt = strtolower($format);
        return match ($fmt) {
            'xlsx' => new XlsxWriter($this->spreadsheet),
            'xls' => new XlsWriter($this->spreadsheet),
            'csv' => new CsvWriter($this->spreadsheet),
            'html' => new HtmlWriter($this->spreadsheet),
            'pdf' => (function () {
                if (!class_exists('Mpdf\\Mpdf')) {
                    throw new ExcelException('PDF export requires mpdf/mpdf to be installed.');
                }
                return new PdfWriter($this->spreadsheet);
            })(),
            default => throw new ExcelException('Unsupported export format: ' . $format),
        };
    }

    /**
     * Convert raw row (keys A,B,C...) to processed row according to mapping and types.
     *
     * @param array<string,mixed> $rawRow
     * @return array<string,mixed>
     */
    private function processRow(array $rawRow): array
    {
        // If no columns configured, return raw with cleaned values and letters as keys
        if (empty($this->columns)) {
            $out = [];
            foreach ($rawRow as $letter => $value) {
                $out[$letter] = $this->parseValue('string', $value, null);
            }
            return $out;
        }

        $out = [];
        foreach ($this->columns as $letter => $meta) {
            $name = $meta['name'];
            $type = $meta['type'] ?? 'string';
            $format = $meta['format'] ?? null;
            $value = $rawRow[$letter] ?? null;
            $out[$name] = $this->parseValue($type, $value, $format);
        }
        return $out;
    }

    /**
     * Parse value according to type and optional format.
     * Supported types: number, decimal, currency, date, datetime, time, string
     *
     * @param string $type
     * @param mixed $value
     * @param string|null $format
     * @return mixed
     */
    private function parseValue(string $type, mixed $value, ?string $format): mixed
    {
        return match (strtolower($type)) {
            'number' => $this->parseNumber($value),
            'decimal' => $this->parseDecimal($value),
            'currency' => $this->parseCurrency($value),
            'date' => $this->parseDate($value, $format),
            'datetime' => $this->parseDateTime($value, $format),
            'time' => $this->parseTime($value, $format),
            default => $this->normalizeString($value),
        };
    }

    /**
     * Normalize strings: trim and collapse whitespace.
     *
     * @param mixed $v
     * @return string
     */
    private function normalizeString(mixed $v): string
    {
        $s = is_scalar($v) ? (string)$v : '';
        $s = trim($s);
        $s = preg_replace('/\s+/', ' ', $s);
        return $s ?? '';
    }

    /**
     * Normalize a numeric-like string handling thousands and decimal separators.
     * Supports both European (comma decimal) and US (dot decimal) formats.
     *
     * @param mixed $value
     * @return string|null Normalized number string using '.' as decimal or null
     */
    private function normalizeNumberString(mixed $value): ?string
    {
        if ($value === null || $value === '') {
            return null;
        }
        if (is_int($value) || is_float($value)) {
            return (string)$value;
        }
        $orig = trim((string)$value);
        if ($orig === '') {
            return null;
        }
        $s = $orig;
        // Keep digits, comma, dot, minus; strip other symbols/currency
        $s = preg_replace('/[^0-9,\.-]/', '', $s);
        if ($s === '' || $s === null) {
            return null;
        }

        $commaPos = strrpos($s, ',');
        $dotPos = strrpos($s, '.');

        if ($commaPos !== false && $dotPos !== false) {
            // Both present: decide decimal by last occurrence
            if ($commaPos > $dotPos) {
                // Comma is decimal, dots are thousands
                $s = str_replace('.', '', $s);
                $s = str_replace(',', '.', $s);
            } else {
                // Dot is decimal, commas are thousands
                $s = str_replace(',', '', $s);
            }
        } elseif ($commaPos !== false && $dotPos === false) {
            // Only comma -> treat as decimal
            $s = str_replace(',', '.', $s);
        } elseif ($dotPos !== false && $commaPos === false) {
            // Only dot -> decimal already; remove stray commas just in case
            $s = str_replace(',', '', $s);
        } else {
            // No separators: just digits and optional minus
        }

        // Accounting negatives: parentheses or trailing minus
        $hasParens = preg_match('/^\(.*\)$/', $orig) === 1;
        $hasTrailingMinus = preg_match('/^-?\d+(?:[.,]\d+)?-$/', $orig) === 1;
        if (($hasParens || $hasTrailingMinus) && $s !== null && $s !== '') {
            $s = '-' . rtrim(ltrim($s, '-'), '-');
        }

        return $s;
    }

    /**
     * Parse number to int or float.
     *
     * @param mixed $value
     * @return int|float|null
     */
    private function parseNumber(mixed $value): int|float|null
    {
        $clean = $this->normalizeNumberString($value);
        if ($clean === null) {
            return null;
        }
        return str_contains($clean, '.') ? (float)$clean : (int)$clean;
    }

    /**
     * Parse decimal to float.
     *
     * @param mixed $value
     * @return float|null
     */
    private function parseDecimal(mixed $value): ?float
    {
        $clean = $this->normalizeNumberString($value);
        return ($clean === null) ? null : (float)$clean;
    }

    /**
     * Parse currency to float.
     *
     * @param mixed $value
     * @return float|null
     */
    private function parseCurrency(mixed $value): ?float
    {
        $clean = $this->normalizeNumberString($value);
        return ($clean === null) ? null : (float)$clean;
    }

    /**
     * Convert Excel cell value to DateTimeInterface when possible.
     *
     * @param mixed $v
     * @return \DateTimeInterface|null
     */
    private function excelToDateTime(mixed $v): ?\DateTimeInterface
    {
        if ($v === null || $v === '') {
            return null;
        }
        if (is_numeric($v)) {
            try {
                return ExcelDate::excelToDateTimeObject((float)$v);
            } catch (\Throwable) {
                return null;
            }
        }
        if (is_string($v)) {
            try {
                return new \DateTimeImmutable($v);
            } catch (\Throwable) {
                return null;
            }
        }
        return null;
    }

    /**
     * Parse date value to formatted string.
     *
     * @param mixed $value
     * @param string|null $format
     * @return string|null
     */
    private function parseDate(mixed $value, ?string $format): ?string
    {
        $dt = $this->excelToDateTime($value);
        if ($dt === null) {
            return null;
        }
        return $format ? $dt->format($format) : $dt->format('Y-m-d');
    }

    /**
     * Parse datetime value to formatted string.
     *
     * @param mixed $value
     * @param string|null $format
     * @return string|null
     */
    private function parseDateTime(mixed $value, ?string $format): ?string
    {
        $dt = $this->excelToDateTime($value);
        if ($dt === null) {
            return null;
        }
        return $format ? $dt->format($format) : $dt->format('Y-m-d H:i:s');
    }

    /**
     * Parse time value to formatted string.
     *
     * @param mixed $value
     * @param string|null $format
     * @return string|null
     */
    private function parseTime(mixed $value, ?string $format): ?string
    {
        $dt = $this->excelToDateTime($value);
        if ($dt === null) {
            return null;
        }
        return $format ? $dt->format($format) : $dt->format('H:i:s');
    }

    /**
     * Resolve a column identifier (letter or mapped name) to a column letter.
     *
     * @param string $column
     * @return string
     */
    private function resolveColumnLetter(string $column): string
    {
        $column = trim($column);
        if (preg_match('/^[A-Za-z]+$/', $column)) {
            return strtoupper($column);
        }
        // Try to find by mapped name
        foreach ($this->columns as $letter => $meta) {
            if (strcasecmp($meta['name'], $column) === 0) {
                return $letter;
            }
        }
        // Fallback: assume letter
        return strtoupper($column);
    }

    /**
     * Evaluate if a value matches a condition with an operator.
     *
     * @param mixed $actual
     * @param mixed $expected
     * @param string $operator
     * @return bool
     */
    private function matchesCondition(mixed $actual, mixed $expected, string $operator): bool
    {
        $op = strtolower($operator);
        $a = is_scalar($actual) ? (string)$actual : '';
        $e = is_scalar($expected) ? (string)$expected : '';
        return match ($op) {
            '=' => $a === $e,
            '!=' => $a !== $e,
            'contains' => $e === '' ? false : str_contains($a, $e),
            'starts_with' => $e === '' ? false : str_starts_with($a, $e),
            'ends_with' => $e === '' ? false : str_ends_with($a, $e),
            'regex' => @preg_match($e, $a) === 1,
            default => false,
        };
    }

    /**
     * Determine if a processed row should be considered empty.
     *
     * @param array<string,mixed> $row
     * @return bool
     */
    private function isRowEmpty(array $row): bool
    {
        foreach ($row as $value) {
            $s = is_scalar($value) ? trim((string)$value) : '';
            if ($s !== '' && !in_array($s, $this->emptyChars, true)) {
                return false;
            }
        }
        return true;
    }

    /**
     * Get sheet by name or index.
     *
     * @param string|int $sheetNameOrIndex
     * @return Worksheet
     */
    private function getSheetByNameOrIndex(string|int $sheetNameOrIndex): Worksheet
    {
        $this->ensureSpreadsheetIsLoaded();
        if (is_int($sheetNameOrIndex)) {
            $sheet = $this->spreadsheet?->getSheet($sheetNameOrIndex);
            if (!$sheet instanceof Worksheet) {
                throw new ExcelException('Sheet index not found: ' . $sheetNameOrIndex);
            }
            return $sheet;
        }
        $sheet = $this->spreadsheet?->getSheetByName($sheetNameOrIndex);
        if (!$sheet instanceof Worksheet) {
            throw new ExcelException('Sheet name not found: ' . $sheetNameOrIndex);
        }
        return $sheet;
    }

    /**
     * Utility to check if array is associative.
     *
     * @param array $arr
     * @return bool
     */
    private static function isAssocArray(array $arr): bool
    {
        return $arr !== [] && array_keys($arr) !== range(0, count($arr) - 1);
    }

    /**
     * Destructor ensures resources are released.
     */
    public function __destruct()
    {
        $this->free();
    }
}

/**
 * Excel specific exception.
 */
final class ExcelException extends \RuntimeException {}
