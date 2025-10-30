<?php

declare(strict_types=1);

require_once __DIR__ . '/../vendor/autoload.php';

use Fazton\Excel;
use Fazton\ExcelException;
use PhpOffice\PhpSpreadsheet\Style\NumberFormat;
use PhpOffice\PhpSpreadsheet\Shared\Date as ExcelDate;

// Paths
$outDir   = __DIR__ . DIRECTORY_SEPARATOR . 'output';
$logFile  = $outDir . DIRECTORY_SEPARATOR . 'export.log';
$source   = $outDir . DIRECTORY_SEPARATOR . 'source.csv';
$outXlsx  = $outDir . DIRECTORY_SEPARATOR . 'export.xlsx';
$outCsv   = $outDir . DIRECTORY_SEPARATOR . 'export.csv';

// Ensure output directory exists
if (!is_dir($outDir)) {
    mkdir($outDir, 0777, true);
}

// Simple logger (stdout + file)
function logMessage(string $message, string $logFile): void
{
    $line = '[' . date('Y-m-d H:i:s') . '] ' . $message . PHP_EOL;
    echo $line;
    file_put_contents($logFile, $line, FILE_APPEND);
}

// Generate a sample CSV source with >= 25 records if missing
function ensureSourceCsv(string $path): void
{
    if (is_file($path)) {
        return;
    }
    $rows = [];
    $rows[] = ['id', 'name', 'amount', 'date'];
    $names = ['ALICE', 'BOB', 'CAROL', 'DAVE', 'ERIN', 'FRANK', 'GINA', 'HANK', 'IVY', 'JACK'];
    $dateBase = new DateTime('2024-01-01');
    for ($i = 1; $i <= 28; $i++) {
        $name   = $names[$i % count($names)];
        $amount = number_format(mt_rand(100, 9999) / 100, 2, '.', '');
        $date   = clone $dateBase;
        $date->modify('+' . $i . ' day');
        $rows[] = [$i, $name, $amount, $date->format('Y-m-d')];
    }
    // Introduce a few invalid rows (name empty, negative amount, bad date)
    $rows[5]  = [5, '', '20.00', '2024-01-06'];
    $rows[12] = [12, 'CAROL', '-9.99', '2024-01-13'];
    $rows[20] = [20, 'FRANK', '15.00', 'not-a-date'];
    $fh = fopen($path, 'w');
    foreach ($rows as $r) {
        fputcsv($fh, $r);
    }
    fclose($fh);
}

try {
    logMessage('Starting export pipeline', $logFile);

    ensureSourceCsv($source);
    logMessage('Source ensured at: ' . $source, $logFile);

    // 1) Read data from source via Facade/Reader
    $reader = Excel::load($source)
        ->setColumns([
            'A' => 'id',
            'B' => 'name',
            'C' => 'amount',
            'D' => 'date',
        ])
        ->skipHeader(true);

    // 2) Process in batches and validate integrity
    $validRows = [];
    $invalidCount = 0;
    $processedCount = 0;

    $reader->chunk(10, function (array $batch) use (&$validRows, &$invalidCount, &$processedCount, $logFile): void {
        foreach ($batch as $row) {
            $processedCount++;
            $id     = (string)($row['id'] ?? '');
            $name   = (string)($row['name'] ?? '');
            $amount = (string)($row['amount'] ?? '');
            $date   = (string)($row['date'] ?? '');

            $errors = [];

            if ($id === '' || !ctype_digit($id) || (int)$id <= 0) {
                $errors[] = 'Invalid id';
            }
            if (trim($name) === '') {
                $errors[] = 'Empty name';
            }
            if ($amount === '' || !is_numeric($amount) || (float)$amount < 0) {
                $errors[] = 'Invalid amount';
            }
            $dt = DateTime::createFromFormat('Y-m-d', $date);
            if ($dt === false) {
                $errors[] = 'Invalid date';
            }

            if (!empty($errors)) {
                $invalidCount++;
                logMessage('Record rejected (id=' . $id . '): ' . implode(', ', $errors), $logFile);
                continue;
            }

            // 3) Map columns and apply formats (prepare numeric/date serials)
            $validRows[] = [
                'ID'     => (int)$id,
                'NAME'   => $name,
                'AMOUNT' => (float)$amount,
                'DATE'   => ExcelDate::stringToExcel($dt->format('Y-m-d')),
            ];
        }
        logMessage('Processed batch of ' . count($batch) . ' rows', $logFile);
    });

    logMessage('Processed total: ' . $processedCount . ', invalid: ' . $invalidCount . ', valid: ' . count($validRows), $logFile);

    // 4) Guarantee quality: ensure we have at least 20 valid records
    if (count($validRows) < 20) {
        throw new ExcelException('Insufficient valid records for export: ' . count($validRows));
    }

    // 5) Generate output with consistent formats via Facade/Writer
    $writer = Excel::create();
    $writer->writeData($validRows, includeHeaders: true, options: [
        'columnFormats' => [
            'C' => NumberFormat::FORMAT_NUMBER_00,          // amount
            'D' => NumberFormat::FORMAT_DATE_YYYYMMDD,      // date
        ],
        'headerStyle' => [
            'font' => ['bold' => true],
            'alignment' => ['horizontal' => PhpOffice\PhpSpreadsheet\Style\Alignment::HORIZONTAL_CENTER],
        ],
        'rowStyle' => [
            'alignment' => ['horizontal' => PhpOffice\PhpSpreadsheet\Style\Alignment::HORIZONTAL_LEFT],
        ],
    ])
        ->autoSizeColumns(1, 4);

    $writer->save($outXlsx, 'Xlsx');
    $writer->save($outCsv,  'Csv');

    logMessage('Export completed: ' . $outXlsx, $logFile);
    logMessage('Export completed: ' . $outCsv,  $logFile);
    logMessage('Pipeline finished successfully', $logFile);
} catch (ExcelException $e) {
    logMessage('ExcelException: ' . $e->getMessage(), $logFile);
    exit(1);
} catch (Throwable $e) {
    logMessage('Unexpected error: ' . $e->getMessage(), $logFile);
    exit(1);
}
