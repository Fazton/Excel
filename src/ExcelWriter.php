<?php

declare(strict_types=1);

namespace Fazton;

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
use PhpOffice\PhpSpreadsheet\Cell\Coordinate;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx as XlsxWriter;
use PhpOffice\PhpSpreadsheet\Writer\Xls as XlsWriter;
use PhpOffice\PhpSpreadsheet\Writer\Csv as CsvWriter;
use PhpOffice\PhpSpreadsheet\Writer\Html as HtmlWriter;
use PhpOffice\PhpSpreadsheet\Writer\Pdf\Mpdf as PdfWriter;
use PhpOffice\PhpSpreadsheet\Style\Fill;
use PhpOffice\PhpSpreadsheet\Style\Border;
use PhpOffice\PhpSpreadsheet\Style\Alignment;
use PhpOffice\PhpSpreadsheet\Style\NumberFormat;

/**
 * ExcelWriter
 *
 * Module to create and export Excel/XLSX/XLS/CSV/HTML/PDF files supporting:
 * - Writing data to worksheets
 * - Advanced styles (number formats, colors, borders, fonts)
 * - Multiple sheets within a single workbook
 * - Document properties and protection
 * - Memory/performance optimization for large volumes
 * - Error handling and validations consistent with the project
 */
final class ExcelWriter
{
    /** @var Spreadsheet|null */
    private ?Spreadsheet $spreadsheet = null;

    /** @var string|null */
    private ?string $fileName = null;

    /** @var array<string,mixed> */
    private array $writerOptions = [
        'preCalculateFormulas' => false,
        'useDiskCaching' => true,
        'diskCachingDir' => null,
        'csvDelimiter' => ',',
        'csvEnclosure' => '"',
    ];

    /**
     * Private constructor; use create().
     */
    private function __construct() {}

    /**
     * Creates a new workbook and activates Sheet1 by default.
     *
     * @return static
     */
    public static function create(): static
    {
        $self = new static();
        $self->spreadsheet = new Spreadsheet();
        $self->spreadsheet->getActiveSheet()->setTitle('Sheet1');
        return $self;
    }

    /**
     * Sets the output file name (optional).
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
     * Adds a new sheet and sets it as active.
     *
     * @param string $name
     * @return self
     */
    public function addSheet(string $name): self
    {
        $this->ensureSpreadsheet();
        $this->validateSheetName($name);
        $sheet = new Worksheet($this->spreadsheet, $name);
        $this->spreadsheet->addSheet($sheet);
        $this->spreadsheet->setActiveSheetIndexByName($name);
        return $this;
    }

    /**
     * Renames an existing sheet (by index or name).
     *
     * @param string|int $sheetNameOrIndex
     * @param string $newName
     * @return self
     */
    public function renameSheet(string|int $sheetNameOrIndex, string $newName): self
    {
        $this->ensureSpreadsheet();
        $this->validateSheetName($newName);
        $sheet = $this->getSheetByNameOrIndex($sheetNameOrIndex);
        $sheet->setTitle($newName);
        return $this;
    }

    /**
     * Changes the active sheet by name or index.
     *
     * @param string|int $sheetNameOrIndex
     * @return self
     */
    public function setActiveSheet(string|int $sheetNameOrIndex): self
    {
        $sheet = $this->getSheetByNameOrIndex($sheetNameOrIndex);
        $this->spreadsheet?->setActiveSheetIndex($sheet->getParent()->getIndex($sheet));
        return $this;
    }

    /**
     * Writes an array of data to the specified sheet or the active one.
     * - Supports associative or indexed arrays.
     * - Can include headers.
     * - Applies column formats and header/row styles.
     *
     * @param array<int,array<string|int,mixed>> $data Data to write
     * @param string|null $sheetName Sheet name (null = active sheet)
     * @param bool $includeHeaders Whether to include headers
     * @param array<string,mixed> $options Options: columnFormats, headerStyle, rowStyle
     * @return self
     */
    public function writeData(
        array $data,
        ?string $sheetName = null,
        bool $includeHeaders = true,
        array $options = []
    ): self {
        $this->ensureSpreadsheet();

        // Extract options (sheetName parameter takes precedence)
        $columnFormats = $options['columnFormats'] ?? [];
        $headerStyle = $options['headerStyle'] ?? [];
        $rowStyle = $options['rowStyle'] ?? [];

        $sheet = $sheetName !== null
            ? $this->getSheetByNameOrIndex($sheetName)
            : $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('Active sheet is not available.');
        }

        $rowIndex = 1;
        $maxCols = 0;

        if (!empty($data)) {
            $firstRow = $data[0];
            $isAssoc = self::isAssocArray($firstRow);

            if ($includeHeaders) {
                $headers = $isAssoc ? array_keys($firstRow) : (array) $firstRow;
                foreach ($headers as $colIndex => $header) {
                    $coord = Coordinate::stringFromColumnIndex($colIndex + 1) . $rowIndex;
                    $sheet->setCellValue($coord, (string)$header);
                }
                $maxCols = max($maxCols, count($headers));
                if (!empty($headerStyle)) {
                    $this->applyStyleToRow($sheet, $rowIndex, 1, $maxCols, $headerStyle);
                }
                $rowIndex++;
            }

            $rowsToWrite = $includeHeaders && !$isAssoc ? array_slice($data, 1) : $data;
            foreach ($rowsToWrite as $row) {
                $values = $isAssoc ? array_values($row) : $row;
                foreach ($values as $colIndex => $value) {
                    $col = Coordinate::stringFromColumnIndex($colIndex + 1);
                    $sheet->setCellValue($col . $rowIndex, $value);
                }
                $maxCols = max($maxCols, count($values));
                if (!empty($rowStyle)) {
                    $this->applyStyleToRow($sheet, $rowIndex, 1, $maxCols, $rowStyle);
                }
                $rowIndex++;
            }
        }

        // Column formats
        if (!empty($columnFormats)) {
            foreach ($columnFormats as $letter => $fmt) {
                $letter = strtoupper(trim((string)$letter));
                if (!preg_match('/^[A-Z]+$/', $letter)) {
                    throw new ExcelException('Invalid column letter for format: ' . $letter);
                }
                $sheet->getStyle($letter . '1:' . $letter . ($rowIndex - 1))
                    ->getNumberFormat()->setFormatCode($fmt);
            }
        }

        return $this;
    }

    /**
     * Sets a value in a cell and applies optional style/format.
     *
     * @param string $cell e.g. "B3"
     * @param mixed $value
     * @param array<string,mixed> $style
     * @param string|null $numberFormat
     * @return self
     */
    public function setCell(string $cell, mixed $value, array $style = [], ?string $numberFormat = null): self
    {
        $this->ensureSpreadsheet();
        $sheet = $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('Active sheet is not available.');
        }
        $sheet->setCellValue($cell, $value);
        if (!empty($style)) {
            $sheet->getStyle($cell)->applyFromArray($this->normalizeStyleArray($style));
        }
        if ($numberFormat !== null) {
            $sheet->getStyle($cell)->getNumberFormat()->setFormatCode($numberFormat);
        }
        return $this;
    }

    /**
     * Applies an advanced style to a range (e.g. "A1:C3").
     *
     * @param string $range
     * @param array<string,mixed> $style
     * @return self
     */
    public function applyStyle(string $range, array $style): self
    {
        $this->ensureSpreadsheet();
        $sheet = $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('Active sheet is not available.');
        }
        $sheet->getStyle($range)->applyFromArray($this->normalizeStyleArray($style));
        return $this;
    }

    /**
     * Imports an HTML table and writes it into the target sheet.
     *
     * Supported options:
     * - startCell: initial cell (default 'A1')
     * - detectHeader: if true, apply header style to <th>
     * - autoSize: if true, auto-size used columns
     *
     * Basic inline styles per cell are supported: background-color, color,
     * font-weight, font-style, text-align, font-size and simple borders.
     *
     * @param string $html HTML content containing a <table>
     * @param string|null $sheetName Target sheet name (null = active)
     * @param array<string,mixed> $options Additional options
     * @return self
     */
    /**
     * Writes an HTML table into the target sheet.
     * Alias of import, semantically representing write from HTML.
     *
     * @param string $html HTML content containing a <table>
     * @param string|null $sheetName Target sheet name (null = active)
     * @param array<string,mixed> $options Additional options
     * @return self
     */
    public function writeHtml(string $html, ?string $sheetName = null, array $options = []): self
    {
        $this->ensureSpreadsheet();
        $sheet = $sheetName !== null ? $this->getSheetByNameOrIndex($sheetName) : $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('Active sheet is not available.');
        }

        $startCell = (string)($options['startCell'] ?? 'A1');
        [$startColLetter, $startRow] = [$startCell, 1];
        // Extract column and row index from startCell
        $startColLetter = preg_replace('/\d+/', '', $startCell) ?? 'A';
        $startRowMatch = preg_replace('/[^\d]/', '', $startCell);
        $startRow = $startRowMatch !== '' ? (int)$startRowMatch : 1;
        $startColIndex = Coordinate::columnIndexFromString($startColLetter);

        $detectHeader = (bool)($options['detectHeader'] ?? true);
        $autoSize = (bool)($options['autoSize'] ?? true);

        // Parse HTML
        $dom = new \DOMDocument();
        // Suppress warnings for malformed HTML
        @$dom->loadHTML($html);
        $tables = $dom->getElementsByTagName('table');
        if ($tables->length === 0) {
            throw new ExcelException('No <table> found in provided HTML.');
        }
        /** @var \DOMElement $table */
        $table = $tables->item(0);

        $currentRow = $startRow;
        $maxColUsed = $startColIndex;
        // Occupancy grid to handle rowspan/colspan
        $occupied = [];

        // Colgroup: map column widths from inline styles in <col>
        $cols = $table->getElementsByTagName('col');
        if ($cols->length > 0) {
            $offset = 0;
            for ($i = 0; $i < $cols->length; $i++) {
                $colEl = $cols->item($i);
                if (!$colEl instanceof \DOMElement) {
                    continue;
                }
                $styleAttr = $colEl->getAttribute('style') ?? '';
                $widthVal = $this->extractCssValue($styleAttr, 'width');
                if ($widthVal !== null) {
                    $widthChars = $this->columnWidthFromCssLength($widthVal);
                    if ($widthChars > 0) {
                        $sheet->getColumnDimensionByColumn($startColIndex + $offset)->setWidth($widthChars);
                    }
                }
                $offset++;
            }
        }

        $rows = $table->getElementsByTagName('tr');
        foreach ($rows as $tr) {
            $currentCol = $startColIndex;

            // Skip columns occupied by previous rowspans
            while (!empty($occupied[$currentRow][$currentCol])) {
                $currentCol++;
            }

            // Row height from inline style in <tr>
            $trStyle = $tr instanceof \DOMElement ? ($tr->getAttribute('style') ?? '') : '';
            $rowHeightVal = $this->extractCssValue($trStyle, 'height');
            if ($rowHeightVal !== null) {
                $heightPoints = $this->rowHeightFromCssLength($rowHeightVal);
                if ($heightPoints > 0) {
                    $sheet->getRowDimension($currentRow)->setRowHeight($heightPoints);
                }
            }

            // Get cells (th or td)
            $cells = [];
            foreach (['th', 'td'] as $tag) {
                $nodeList = $tr->getElementsByTagName($tag);
                for ($i = 0; $i < $nodeList->length; $i++) {
                    $cells[] = $nodeList->item($i);
                }
                if (!empty($cells)) break;
            }

            foreach ($cells as $cellNode) {
                if (!$cellNode instanceof \DOMElement) continue;
                $isHeader = $detectHeader && (strtolower($cellNode->tagName) === 'th');
                $text = trim($cellNode->textContent ?? '');

                // Inline styles
                $styleAttr = $cellNode->getAttribute('style') ?? '';
                $style = $this->cssToStyleArray($styleAttr);
                if ($isHeader) {
                    $style['font']['bold'] = true;
                }

                // Handle colspan/rowspan
                $colspan = (int)($cellNode->getAttribute('colspan') ?: '1');
                $rowspan = (int)($cellNode->getAttribute('rowspan') ?: '1');

                // Advance to the first free column in this row
                while (!empty($occupied[$currentRow][$currentCol])) {
                    $currentCol++;
                }

                $coordStart = Coordinate::stringFromColumnIndex($currentCol) . $currentRow;
                $sheet->setCellValue($coordStart, $text);
                if (!empty($style)) {
                    $sheet->getStyle($coordStart)->applyFromArray($this->normalizeStyleArray($style));
                }

                // Mark occupancy and merge if applicable
                $endCol = $currentCol + $colspan - 1;
                $endRow = $currentRow + $rowspan - 1;
                for ($r = $currentRow; $r <= $endRow; $r++) {
                    for ($c = $currentCol; $c <= $endCol; $c++) {
                        $occupied[$r][$c] = true;
                    }
                }
                if ($colspan > 1 || $rowspan > 1) {
                    $coordEnd = Coordinate::stringFromColumnIndex($endCol) . $endRow;
                    $sheet->mergeCells($coordStart . ':' . $coordEnd);
                }

                $maxColUsed = max($maxColUsed, $endCol);
                $currentCol = $endCol + 1;
            }

            $currentRow++;
        }

        if ($autoSize) {
            $this->autoSizeColumns($startColIndex, $maxColUsed, $sheetName);
        }

        return $this;
    }

    /**
     * Auto-sizes column widths in the given range.
     *
     * @param int $fromIndex Starting column (1=A)
     * @param int|null $toIndex Ending column, if null uses the last
     * @param string|null $sheetName
     * @return self
     */
    public function autoSizeColumns(int $fromIndex = 1, ?int $toIndex = null, ?string $sheetName = null): self
    {
        $this->ensureSpreadsheet();
        $sheet = $sheetName !== null ? $this->getSheetByNameOrIndex($sheetName) : $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('Active sheet is not available.');
        }
        $maxIndex = $toIndex ?? Coordinate::columnIndexFromString($sheet->getHighestColumn());
        for ($i = $fromIndex; $i <= $maxIndex; $i++) {
            $sheet->getColumnDimensionByColumn($i)->setAutoSize(true);
        }
        return $this;
    }

    /**
     * Merges cells in a range.
     *
     * @param string $range
     * @return self
     */
    public function mergeCells(string $range): self
    {
        $this->ensureSpreadsheet();
        $sheet = $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('Active sheet is not available.');
        }
        $sheet->mergeCells($range);
        return $this;
    }

    /**
     * Enables AutoFilter in a range.
     *
     * @param string $range
     * @return self
     */
    public function setAutoFilter(string $range): self
    {
        $this->ensureSpreadsheet();
        $sheet = $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('Active sheet is not available.');
        }
        $sheet->setAutoFilter($range);
        return $this;
    }

    /**
     * Sets document properties/metadata.
     * Supported keys: creator, lastModifiedBy, title, description, subject,
     * keywords, category, company.
     *
     * @param array<string,string> $props
     * @return self
     */
    public function setProperties(array $props): self
    {
        $this->ensureSpreadsheet();
        $p = $this->spreadsheet->getProperties();
        if (isset($props['creator'])) {
            $p->setCreator($props['creator']);
        }
        if (isset($props['lastModifiedBy'])) {
            $p->setLastModifiedBy($props['lastModifiedBy']);
        }
        if (isset($props['title'])) {
            $p->setTitle($props['title']);
        }
        if (isset($props['description'])) {
            $p->setDescription($props['description']);
        }
        if (isset($props['subject'])) {
            $p->setSubject($props['subject']);
        }
        if (isset($props['keywords'])) {
            $p->setKeywords($props['keywords']);
        }
        if (isset($props['category'])) {
            $p->setCategory($props['category']);
        }
        if (isset($props['company'])) {
            $p->setCompany($props['company']);
        }
        return $this;
    }

    /**
     * Protects a sheet with password and options.
     *
     * @param string|null $sheetName
     * @param string|null $password
     * @param array<string,bool> $options e.g. ['formatCells'=>false, 'insertRows'=>false]
     * @return self
     */
    public function protectSheet(?string $sheetName = null, ?string $password = null, array $options = []): self
    {
        $this->ensureSpreadsheet();
        $sheet = $sheetName !== null ? $this->getSheetByNameOrIndex($sheetName) : $this->spreadsheet?->getActiveSheet();
        if ($sheet === null) {
            throw new ExcelException('Active sheet is not available.');
        }
        $prot = $sheet->getProtection();
        $prot->setSheet(true);
        if ($password) {
            $prot->setPassword($password);
        }
        foreach ($options as $k => $v) {
            // Map common options
            switch ($k) {
                case 'formatCells':
                    $prot->setFormatCells((bool)$v);
                    break;
                case 'formatRows':
                    $prot->setFormatRows((bool)$v);
                    break;
                case 'formatColumns':
                    $prot->setFormatColumns((bool)$v);
                    break;
                case 'insertRows':
                    $prot->setInsertRows((bool)$v);
                    break;
                case 'insertColumns':
                    $prot->setInsertColumns((bool)$v);
                    break;
                case 'deleteRows':
                    $prot->setDeleteRows((bool)$v);
                    break;
                case 'deleteColumns':
                    $prot->setDeleteColumns((bool)$v);
                    break;
                case 'sort':
                    $prot->setSort((bool)$v);
                    break;
                case 'autoFilter':
                    $prot->setAutoFilter((bool)$v);
                    break;
                case 'objects':
                    $prot->setObjects((bool)$v);
                    break;
                case 'scenarios':
                    $prot->setScenarios((bool)$v);
                    break;
            }
        }
        return $this;
    }

    /**
     * Protects the entire workbook (structure and windows).
     *
     * @param string|null $password
     * @return self
     */
    public function protectWorkbook(?string $password = null): self
    {
        $this->ensureSpreadsheet();
        $sec = $this->spreadsheet->getSecurity();
        $sec->setLockWindows(true);
        $sec->setLockStructure(true);
        if ($password) {
            $sec->setWorkbookPassword($password);
        }
        return $this;
    }

    /**
     * Configures writer performance options.
     *
     * @param array<string,mixed> $options
     * @return self
     */
    public function configureWriter(array $options): self
    {
        foreach ($options as $k => $v) {
            if (array_key_exists($k, $this->writerOptions)) {
                $this->writerOptions[$k] = $v;
            }
        }
        return $this;
    }

    /**
     * Saves the workbook to disk in the specified format.
     * Supports: Xlsx, Xls, Csv, Html, Pdf (requires mpdf/mpdf).
     *
     * @param string|null $filePath File path (uses fileName if null)
     * @param string $format File format
     * @return string Saved file path
     */
    public function save(?string $filePath = null, string $format = 'Xlsx'): string
    {
        $this->ensureSpreadsheet();

        if ($filePath === null) {
            if ($this->fileName === null) {
                throw new ExcelException('No file path provided and no fileName configured.');
            }
            $filePath = $this->fileName;
        }

        $writer = $this->createWriter($format);
        $writer->save($filePath);
        return $filePath;
    }

    /**
     * Sends the generated file to output for download.
     *
     * @param string $filename
     * @param string $format
     * @return void
     */
    public function download(string $filename, string $format = 'Xlsx'): void
    {
        $this->ensureSpreadsheet();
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
     * Releases resources and memory.
     */
    public function free(): void
    {
        if ($this->spreadsheet !== null) {
            $this->spreadsheet->disconnectWorksheets();
        }
        $this->spreadsheet = null;
    }

    /**
     * Destructor to free memory.
     */
    public function __destruct()
    {
        $this->free();
    }

    // ==========================
    // Internal helpers
    // ==========================

    /**
     * @return void
     */
    private function ensureSpreadsheet(): void
    {
        if (!$this->spreadsheet instanceof Spreadsheet) {
            $this->spreadsheet = new Spreadsheet();
            $this->spreadsheet->getActiveSheet()->setTitle('Sheet1');
        }
    }

    /**
     * @param string|int $sheetNameOrIndex
     * @return Worksheet
     */
    private function getSheetByNameOrIndex(string|int $sheetNameOrIndex): Worksheet
    {
        $this->ensureSpreadsheet();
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
     * Validates sheet name (basic Excel restrictions).
     *
     * @param string $name
     * @return void
     */
    private function validateSheetName(string $name): void
    {
        $name = trim($name);
        if ($name === '' || strlen($name) > 31) {
            throw new ExcelException('Invalid sheet name length.');
        }
        if (preg_match('/[\\\\\/\*\[\]:?]/', $name)) {
            throw new ExcelException('Invalid characters in sheet name.');
        }
        if ($this->spreadsheet?->getSheetByName($name) instanceof Worksheet) {
            throw new ExcelException('Sheet name already exists: ' . $name);
        }
    }

    /**
     * Applies a style to an entire row (from colFrom to colTo).
     *
     * @param Worksheet $sheet
     * @param int $rowIndex
     * @param int $colFrom
     * @param int $colTo
     * @param array<string,mixed> $style
     * @return void
     */
    private function applyStyleToRow(Worksheet $sheet, int $rowIndex, int $colFrom, int $colTo, array $style): void
    {
        $start = Coordinate::stringFromColumnIndex($colFrom) . $rowIndex;
        $end = Coordinate::stringFromColumnIndex($colTo) . $rowIndex;
        $sheet->getStyle($start . ':' . $end)->applyFromArray($this->normalizeStyleArray($style));
    }

    /**
     * Converts inline CSS styles to an array compatible with PhpSpreadsheet.
     * Supports: background-color, color, font-weight, font-style, text-align, font-size, border.
     *
     * @param string $css
     * @return array<string,mixed>
     */
    private function cssToStyleArray(string $css): array
    {
        $style = [];
        $rules = [];
        foreach (explode(';', $css) as $rule) {
            $rule = trim($rule);
            if ($rule === '' || !str_contains($rule, ':')) continue;
            [$prop, $val] = array_map('trim', explode(':', $rule, 2));
            $rules[strtolower($prop)] = $val;
        }

        // Background color
        if (isset($rules['background']) || isset($rules['background-color'])) {
            $bg = $rules['background-color'] ?? $rules['background'] ?? null;
            if (is_string($bg)) {
                $rgb = $this->parseCssColor($bg);
                if ($rgb) {
                    $style['fill'] = [
                        'fillType' => Fill::FILL_SOLID,
                        'startColor' => ['rgb' => $rgb]
                    ];
                }
            }
        }

        // Font color
        if (isset($rules['color'])) {
            $rgb = $this->parseCssColor($rules['color']);
            if ($rgb) {
                $style['font']['color'] = ['rgb' => $rgb];
            }
        }

        // Font weight
        if (isset($rules['font-weight'])) {
            $fw = strtolower($rules['font-weight']);
            if ($fw === 'bold' || (is_numeric($fw) && (int)$fw >= 600)) {
                $style['font']['bold'] = true;
            }
        }

        // Font style
        if (isset($rules['font-style']) && strtolower($rules['font-style']) === 'italic') {
            $style['font']['italic'] = true;
        }

        // Font size
        if (isset($rules['font-size'])) {
            $size = $rules['font-size'];
            if (preg_match('/^(\d+(?:\.\d+)?)(px|pt)$/i', $size, $m)) {
                $val = (float)$m[1];
                $unit = strtolower($m[2]);
                // Approximation: 1pt = 1, 1px ~ 0.75pt
                $style['font']['size'] = $unit === 'px' ? (int)round($val * 0.75) : (int)round($val);
            }
        }

        // Text decoration (underline, line-through)
        if (isset($rules['text-decoration'])) {
            $td = strtolower($rules['text-decoration']);
            if (str_contains($td, 'underline')) {
                $style['font']['underline'] = true;
            }
            if (str_contains($td, 'line-through') || str_contains($td, 'strikethrough')) {
                $style['font']['strike'] = true;
            }
        }

        // Font family (primer nombre)
        if (isset($rules['font-family'])) {
            $name = $rules['font-family'];
            // Tomar el primer nombre, quitando comillas
            $parts = array_map('trim', explode(',', $name));
            $primary = $parts[0] ?? '';
            $primary = trim($primary, "'\"");
            if ($primary !== '') {
                $style['font']['name'] = $primary;
            }
        }

        // Text align
        if (isset($rules['text-align'])) {
            $align = strtolower($rules['text-align']);
            $map = [
                'left' => Alignment::HORIZONTAL_LEFT,
                'center' => Alignment::HORIZONTAL_CENTER,
                'right' => Alignment::HORIZONTAL_RIGHT,
                'justify' => Alignment::HORIZONTAL_JUSTIFY,
            ];
            if (isset($map[$align])) {
                $style['alignment']['horizontal'] = $map[$align];
            }
        }

        // Vertical align
        if (isset($rules['vertical-align'])) {
            $valign = strtolower($rules['vertical-align']);
            $vmap = [
                'top' => Alignment::VERTICAL_TOP,
                'middle' => Alignment::VERTICAL_CENTER,
                'center' => Alignment::VERTICAL_CENTER,
                'bottom' => Alignment::VERTICAL_BOTTOM,
            ];
            if (isset($vmap[$valign])) {
                $style['alignment']['vertical'] = $vmap[$valign];
            }
        }

        // Borders: supports shorthand and per-side (top/right/bottom/left)
        $borders = [];

        // Shorthand general: border
        if (isset($rules['border'])) {
            $parsed = $this->parseCssBorderShorthand($rules['border']);
            if (!empty($parsed)) {
                $borders['allBorders'] = $parsed;
            }
        }

        // Combination of border-width/style/color for all sides
        $bw = $rules['border-width'] ?? null;
        $bs = $rules['border-style'] ?? null;
        $bc = $rules['border-color'] ?? null;
        if ($bw || $bs || $bc) {
            $combined = $this->combineBorderParts($bw, $bs, $bc);
            if (!empty($combined)) {
                $borders['outline'] = $combined;
            }
        }

        // Per side
        foreach (['top', 'right', 'bottom', 'left'] as $side) {
            $key = 'border-' . $side;
            if (isset($rules[$key])) {
                $parsed = $this->parseCssBorderShorthand($rules[$key]);
                if (!empty($parsed)) {
                    $borders[$side] = $parsed;
                }
            } else {
                $w = $rules[$key . '-width'] ?? null;
                $s = $rules[$key . '-style'] ?? null;
                $c = $rules[$key . '-color'] ?? null;
                if ($w || $s || $c) {
                    $combined = $this->combineBorderParts($w, $s, $c);
                    if (!empty($combined)) {
                        $borders[$side] = $combined;
                    }
                }
            }
        }

        if (!empty($borders)) {
            $style['borders'] = $borders;
        }

        return $style;
    }

    /**
     * Converts CSS color (#rrggbb or rgb(...)) to hex RGB without '#'.
     *
     * @param string $cssColor
     * @return string|null
     */
    private function parseCssColor(string $cssColor): ?string
    {
        $cssColor = trim(strtolower($cssColor));
        // Hex #rrggbb
        if (preg_match('/#([0-9a-f]{6})/i', $cssColor, $m)) {
            return strtoupper($m[1]);
        }
        // Short hex #rgb
        if (preg_match('/#([0-9a-f]{3})/i', $cssColor, $m)) {
            $h = strtolower($m[1]);
            $r = str_repeat($h[0], 2);
            $g = str_repeat($h[1], 2);
            $b = str_repeat($h[2], 2);
            return strtoupper($r . $g . $b);
        }
        // rgb(r,g,b)
        if (preg_match('/rgb\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)/i', $cssColor, $m)) {
            $r = max(0, min(255, (int)$m[1]));
            $g = max(0, min(255, (int)$m[2]));
            $b = max(0, min(255, (int)$m[3]));
            return strtoupper(sprintf('%02x%02x%02x', $r, $g, $b));
        }
        // rgba(r,g,b,a) -> ignore alpha
        if (preg_match('/rgba\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*,\s*([0-9.]+)\s*\)/i', $cssColor, $m)) {
            $r = max(0, min(255, (int)$m[1]));
            $g = max(0, min(255, (int)$m[2]));
            $b = max(0, min(255, (int)$m[3]));
            return strtoupper(sprintf('%02x%02x%02x', $r, $g, $b));
        }
        // Common named colors
        $named = [
            'black' => '000000',
            'white' => 'FFFFFF',
            'red' => 'FF0000',
            'green' => '008000',
            'blue' => '0000FF',
            'yellow' => 'FFFF00',
            'gray' => '808080',
            'silver' => 'C0C0C0',
            'maroon' => '800000',
            'navy' => '000080',
            'purple' => '800080',
            'teal' => '008080',
            'aqua' => '00FFFF',
            'fuchsia' => 'FF00FF',
            'orange' => 'FFA500',
            'lime' => '00FF00'
        ];
        if (isset($named[$cssColor])) {
            return $named[$cssColor];
        }
        // transparent -> null
        if ($cssColor === 'transparent') {
            return null;
        }
        return null;
    }

    /**
     * Converts CSS border shorthand to a PhpSpreadsheet array.
     * e.g. "1px solid #333" -> ['borderStyle' => Border::BORDER_THIN, 'color' => ['rgb' => '333333']]
     */
    private function parseCssBorderShorthand(string $val): array
    {
        $val = trim($val);
        if ($val === '' || $val === 'none') {
            return [];
        }
        $tokens = preg_split('/\s+/', $val) ?: [];
        $widthPx = null;
        $styleWord = null;
        $colorRgb = null;
        foreach ($tokens as $t) {
            $t = trim($t);
            if ($t === '') continue;
            // width
            if (preg_match('/^(\d+(?:\.\d+)?)(px|pt)$/i', $t, $m)) {
                $num = (float)$m[1];
                $unit = strtolower($m[2]);
                $widthPx = $unit === 'pt' ? $num * (4 / 3) : $num; // 1pt ≈ 1.333px
                continue;
            }
            // style
            if (in_array(strtolower($t), ['solid', 'dashed', 'dotted', 'double', 'none'], true)) {
                $styleWord = strtolower($t);
                continue;
            }
            // color
            $rgb = $this->parseCssColor($t);
            if ($rgb) {
                $colorRgb = $rgb;
                continue;
            }
        }

        $borderStyle = $this->mapBorderStyle($styleWord ?? 'solid', (float)($widthPx ?? 1.0));
        $out = ['borderStyle' => $borderStyle];
        if ($colorRgb) {
            $out['color'] = ['rgb' => $colorRgb];
        }
        return $out;
    }

    /**
     * Combines border parts (width/style/color) into a PhpSpreadsheet array.
     */
    private function combineBorderParts(?string $width, ?string $style, ?string $color): array
    {
        $widthPx = null;
        if (is_string($width) && preg_match('/^(\d+(?:\.\d+)?)(px|pt)$/i', trim($width), $m)) {
            $num = (float)$m[1];
            $unit = strtolower($m[2]);
            $widthPx = $unit === 'pt' ? $num * (4 / 3) : $num;
        }
        $styleWord = is_string($style) ? strtolower(trim($style)) : null;
        $colorRgb = is_string($color) ? $this->parseCssColor($color) : null;
        $borderStyle = $this->mapBorderStyle($styleWord ?? 'solid', (float)($widthPx ?? 1.0));
        $out = ['borderStyle' => $borderStyle];
        if ($colorRgb) {
            $out['color'] = ['rgb' => $colorRgb];
        }
        return $out;
    }

    /**
     * Maps CSS style+thickness to Border::* constant.
     */
    private function mapBorderStyle(string $styleWord, float $widthPx): string
    {
        $styleWord = strtolower($styleWord);
        if ($styleWord === 'dashed') return Border::BORDER_DASHED;
        if ($styleWord === 'dotted') return Border::BORDER_DOTTED;
        if ($styleWord === 'double') return Border::BORDER_DOUBLE;
        if ($styleWord === 'none') return Border::BORDER_NONE;
        // solid -> thickness by px
        if ($widthPx >= 3.0) return Border::BORDER_THICK;
        if ($widthPx >= 2.0) return Border::BORDER_MEDIUM;
        return Border::BORDER_THIN;
    }

    /**
     * Normalizes style array to the format expected by PhpSpreadsheet.
     *
     * @param array<string,mixed> $style
     * @return array<string,mixed>
     */
    private function normalizeStyleArray(array $style): array
    {
        // Helper to normalize color to ARGB
        $toArgb = function ($color) {
            if (is_array($color)) {
                if (isset($color['argb']) && is_string($color['argb'])) {
                    return strtoupper($color['argb']);
                }
                if (isset($color['rgb']) && is_string($color['rgb'])) {
                    $rgb = strtoupper($color['rgb']);
                    return (strlen($rgb) === 6 ? 'FF' . $rgb : $rgb);
                }
            } elseif (is_string($color)) {
                $c = strtoupper(trim($color));
                // If it's 6-digit rgb, prefix FF
                if (preg_match('/^[0-9A-F]{6}$/', $c)) {
                    return 'FF' . $c;
                }
                // Already could be ARGB
                return $c;
            }
            return 'FF000000';
        };

        $out = [];

        // Font
        if (isset($style['font']) && is_array($style['font'])) {
            $font = $style['font'];
            $out['font'] = [
                'bold' => (bool)($font['bold'] ?? false),
                'italic' => (bool)($font['italic'] ?? false),
                'underline' => (bool)($font['underline'] ?? false),
                'strike' => (bool)($font['strike'] ?? false),
                'size' => (int)($font['size'] ?? 0) ?: null,
                'name' => is_string($font['name'] ?? null) ? $font['name'] : null,
                'color' => ['argb' => $toArgb($font['color'] ?? null)],
            ];
        }

        // Fill (supports keys type/color and fillType/startColor)
        if (isset($style['fill']) && is_array($style['fill'])) {
            $fill = $style['fill'];
            $fillType = $fill['type'] ?? $fill['fillType'] ?? Fill::FILL_SOLID;
            // startColor may come as array ['rgb' => ...] or color string in 'color'
            $color = $fill['color'] ?? ($fill['startColor']['rgb'] ?? $fill['startColor']['argb'] ?? null);
            $out['fill'] = [
                'fillType' => $fillType,
                'startColor' => ['argb' => $toArgb($color ?? 'FFFFFFFF')],
            ];
        }

        // Alignment
        if (isset($style['alignment']) && is_array($style['alignment'])) {
            $al = $style['alignment'];
            $out['alignment'] = [
                'horizontal' => $al['horizontal'] ?? Alignment::HORIZONTAL_GENERAL,
                'vertical' => $al['vertical'] ?? Alignment::VERTICAL_BOTTOM,
                'wrapText' => (bool)($al['wrapText'] ?? false),
            ];
        }

        // Borders (accepts 'style' or 'borderStyle', color as string or rgb/argb array)
        if (isset($style['borders']) && is_array($style['borders'])) {
            $borders = [];
            foreach (['allBorders', 'outline', 'inside', 'left', 'right', 'top', 'bottom'] as $k) {
                if (isset($style['borders'][$k]) && is_array($style['borders'][$k])) {
                    $cfg = $style['borders'][$k];
                    $borders[$k] = [
                        'borderStyle' => $cfg['style'] ?? $cfg['borderStyle'] ?? Border::BORDER_NONE,
                        'color' => ['argb' => $toArgb($cfg['color'] ?? null)],
                    ];
                }
            }
            if (!empty($borders)) {
                $out['borders'] = $borders;
            }
        }

        // Number format
        if (isset($style['numberFormat'])) {
            $fmt = is_string($style['numberFormat']) ? $style['numberFormat'] : NumberFormat::FORMAT_GENERAL;
            $out['numberFormat'] = ['formatCode' => $fmt];
        }

        return $out;
    }

    /**
     * Extracts the value of a CSS property from a style string.
     * e.g. extractCssValue('width: 200px; height: 30px', 'width') => '200px'
     */
    private function extractCssValue(string $style, string $prop): ?string
    {
        $prop = strtolower($prop);
        foreach (explode(';', $style) as $rule) {
            $rule = trim($rule);
            if ($rule === '' || !str_contains($rule, ':')) continue;
            [$p, $v] = array_map('trim', explode(':', $rule, 2));
            if (strtolower($p) === $prop) {
                return $v;
            }
        }
        return null;
    }

    /**
     * Converts a CSS length (px, %, em, auto) to approximate column width (Excel unit ~ characters).
     */
    private function columnWidthFromCssLength(string $len): float
    {
        $len = trim($len);
        if ($len === '') return 0.0;
        if (preg_match('/^(\d+(?:\.\d+)?)px$/i', $len, $m)) {
            $px = (float)$m[1];
            return round($px / 7.0, 2); // approx: 1 char ~ 7px (Calibri 11)
        }
        if (preg_match('/^(\d+(?:\.\d+)?)%$/i', $len, $m)) {
            $pct = (float)$m[1];
            return round(($pct / 100.0) * 40.0, 2); // base 40 chars approx
        }
        if (preg_match('/^(\d+(?:\.\d+)?)em$/i', $len, $m)) {
            $em = (float)$m[1];
            return round($em * 2.5, 2); // approx em to chars
        }
        if (strtolower($len) === 'auto') {
            return 0.0; // leave autoSize if applicable
        }
        return 0.0;
    }

    /**
     * Converts a CSS length (px, em) to row height in points.
     */
    private function rowHeightFromCssLength(string $len): float
    {
        $len = trim($len);
        if ($len === '') return 0.0;
        if (preg_match('/^(\d+(?:\.\d+)?)px$/i', $len, $m)) {
            $px = (float)$m[1];
            return round($px * 0.75, 2); // 1px ~ 0.75pt
        }
        if (preg_match('/^(\d+(?:\.\d+)?)em$/i', $len, $m)) {
            $em = (float)$m[1];
            return round($em * 12.0, 2); // base 12pt per em
        }
        return 0.0;
    }

    /**
     * Creates the writer with performance options.
     *
     * @param string $format
     * @return XlsxWriter|XlsWriter|CsvWriter|HtmlWriter|PdfWriter
     */
    private function createWriter(string $format): XlsxWriter|XlsWriter|CsvWriter|HtmlWriter|PdfWriter
    {
        $this->ensureSpreadsheet();
        $fmt = strtolower($format);
        $writer = match ($fmt) {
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

        // Performance options
        if ($writer instanceof XlsxWriter) {
            $pre = (bool)($this->writerOptions['preCalculateFormulas'] ?? false);
            $writer->setPreCalculateFormulas($pre);
            $useCache = (bool)($this->writerOptions['useDiskCaching'] ?? false);
            $dir = $this->writerOptions['diskCachingDir'] ?? null;
            if ($useCache) {
                $writer->setUseDiskCaching(true, is_string($dir) ? $dir : null);
            }
        }
        if ($writer instanceof CsvWriter) {
            $delim = (string)($this->writerOptions['csvDelimiter'] ?? ',');
            $encl = (string)($this->writerOptions['csvEnclosure'] ?? '"');
            $writer->setDelimiter($delim);
            $writer->setEnclosure($encl);
        }

        return $writer;
    }

    /**
     * Checks if an array is associative.
     *
     * @param array $arr
     * @return bool
     */
    private static function isAssocArray(array $arr): bool
    {
        return $arr !== [] && array_keys($arr) !== range(0, count($arr) - 1);
    }
}
