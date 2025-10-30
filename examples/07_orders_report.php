<?php

declare(strict_types=1);

use Fazton\Excel;
use Fazton\ExcelException;
use PhpOffice\PhpSpreadsheet\Shared\Date as ExcelDate;

require __DIR__ . '/../vendor/autoload.php';

// Paths
$outDir = __DIR__ . '/output';
$srcCsv = $outDir . '/orders.csv';
$xlsxPath = $outDir . '/orders_report.xlsx';
$logPath = $outDir . '/orders_report.log';

// Ensure output directory exists
if (!is_dir($outDir)) {
    mkdir($outDir, 0777, true);
}

// Simple logger
$log = function (string $level, string $message) use ($logPath): void {
    $line = sprintf('[%s] %s %s', date('Y-m-d H:i:s'), strtoupper($level), $message);
    echo $line . PHP_EOL;
    file_put_contents($logPath, $line . PHP_EOL, FILE_APPEND);
};

// Generate sample CSV source if missing
if (!file_exists($srcCsv)) {
    $log('INFO', 'Generating sample orders.csv source');
    $rows = [];
    $statuses = ['PENDING', 'PAID', 'CANCELLED'];
    $customers = ['Acme Inc', 'Globex', 'Soylent', 'Initech', 'Umbrella', 'Wayne LLC', 'Stark Industries'];
    $id = 1000;
    for ($i = 0; $i < 36; $i++) {
        $status = $statuses[$i % count($statuses)];
        $cust = $customers[$i % count($customers)];
        $amount = round(mt_rand(1000, 25000) / 100, 2);
        $date = (new DateTimeImmutable('now'))
            ->sub(new DateInterval('P' . mt_rand(0, 180) . 'D'))
            ->format('Y-m-d');
        $rows[] = [$id + $i, $cust, $amount, $date, $status];
    }
    // Inject a few invalid rows
    $rows[] = ['', 'NoName', 120.55, '2024-02-30', 'PAID']; // invalid id and date
    $rows[] = [2000, '', -50.00, '2024-01-10', 'PAID'];      // empty customer & negative amount
    $rows[] = [2001, 'BadStatus Co', 300.00, '2024-03-05', 'UNKNOWN']; // invalid status

    $fh = fopen($srcCsv, 'wb');
    fputcsv($fh, ['id', 'customer', 'total', 'date', 'status']);
    foreach ($rows as $r) {
        fputcsv($fh, $r);
    }
    fclose($fh);
}

// Read and process CSV in chunks
$log('INFO', 'Starting orders report pipeline');
$chunkSize = 15;
$allowedStatuses = ['PENDING', 'PAID', 'CANCELLED'];
$seenIds = [];
$validByStatus = [
    'PAID' => [],
    'PENDING' => [],
    'CANCELLED' => [],
];
$rejects = [];

$file = new SplFileObject($srcCsv);
$file->setFlags(SplFileObject::READ_CSV | SplFileObject::SKIP_EMPTY | SplFileObject::DROP_NEW_LINE);

// Read header
$header = $file->fgetcsv();
if ($header === null || $header === false || count($header) < 5) {
    throw new ExcelException('Invalid or missing CSV header in orders.csv');
}

$batch = [];
while (!$file->eof()) {
    $row = $file->fgetcsv();
    if ($row === null || $row === false) {
        continue;
    }
    if (count($row) < 5) {
        // Skip malformed line
        continue;
    }
    $batch[] = $row;
    if (count($batch) >= $chunkSize) {
        processBatch($batch, $allowedStatuses, $seenIds, $validByStatus, $rejects, $log);
        $batch = [];
    }
}
if (!empty($batch)) {
    processBatch($batch, $allowedStatuses, $seenIds, $validByStatus, $rejects, $log);
}

$totalValid = array_reduce($validByStatus, fn($carry, $items) => $carry + count($items), 0);
$log('INFO', sprintf(
    'Valid totals: PAID=%d, PENDING=%d, CANCELLED=%d, REJECTS=%d',
    count($validByStatus['PAID']),
    count($validByStatus['PENDING']),
    count($validByStatus['CANCELLED']),
    count($rejects)
));

if ($totalValid < 20) {
    throw new ExcelException('Insufficient valid records (<20) to generate report');
}

// Build and save XLSX multi-sheet report
$writer = Excel::create()
    ->configureWriter([
        'useDiskCaching' => true,
        'preCalculateFormulas' => false,
        'diskCachingDir' => sys_get_temp_dir(),
    ]);
// Rename the initial default sheet to avoid 'Sheet1'
$writer->renameSheet(0, 'PAID');

// Helper to render one status sheet with totals
$renderSheet = function (string $sheetName, array $rows) use ($writer): void {
    if (empty($rows)) {
        // Ensure sheet exists even if empty
        $writer->addSheet($sheetName)->writeData([], $sheetName, true, [
            'headerStyle' => [
                'font' => ['bold' => true],
            ],
        ]);
        return;
    }
    // Normalize rows and convert date to Excel serial
    $data = [];
    foreach ($rows as $r) {
        // $r = ['id'=>..,'customer'=>..,'total'=>..,'date'=>'Y-m-d','status'=>..]
        $dt = DateTimeImmutable::createFromFormat('Y-m-d', (string)$r['date']);
        $excelDate = $dt ? ExcelDate::dateTimeToExcel(DateTime::createFromImmutable($dt)) : null;
        $data[] = [
            'ID' => (int)$r['id'],
            'Customer' => (string)$r['customer'],
            'Total' => (float)$r['total'],
            'Date' => $excelDate ?? (string)$r['date'],
            'Status' => (string)$r['status'],
        ];
    }

    $writer->addSheet($sheetName)->writeData($data, $sheetName, true, [
        'headerStyle' => [
            'font' => ['bold' => true],
        ],
        'columnFormats' => [
            'C' => '#,##0.00',      // Total
            'D' => 'dd/mm/yyyy',    // Date
        ],
    ]);

    // Add totals row: SUM of Total column
    $lastDataRow = count($data) + 1; // header at row 1
    $totalsRow = $lastDataRow + 1;
    $writer->setCell('A' . $totalsRow, 'TOTAL', ['font' => ['bold' => true]]);
    $writer->setCell('C' . $totalsRow, '=SUM(C2:C' . $lastDataRow . ')', ['font' => ['bold' => true]]);
};

// Render 'PAID' on the already renamed (active) sheet
// Write without specifying sheetName to use the active sheet
(
    function (array $rows) use ($writer): void {
        $data = [];
        foreach ($rows as $r) {
            $dt = DateTimeImmutable::createFromFormat('Y-m-d', (string)$r['date']);
            $excelDate = $dt ? ExcelDate::dateTimeToExcel(DateTime::createFromImmutable($dt)) : null;
            $data[] = [
                'ID' => (int)$r['id'],
                'Customer' => (string)$r['customer'],
                'Total' => (float)$r['total'],
                'Date' => $excelDate ?? (string)$r['date'],
                'Status' => (string)$r['status'],
            ];
        }

        $writer->writeData($data, null, true, [
            'headerStyle' => [
                'font' => ['bold' => true],
            ],
            'columnFormats' => [
                'C' => '#,##0.00',
                'D' => 'dd/mm/yyyy',
            ],
        ]);

        $lastDataRow = count($data) + 1;
        $totalsRow = $lastDataRow + 1;
        $writer->setCell('A' . $totalsRow, 'TOTAL', ['font' => ['bold' => true]]);
        $writer->setCell('C' . $totalsRow, '=SUM(C2:C' . $lastDataRow . ')', ['font' => ['bold' => true]]);
    }
)($validByStatus['PAID']);
$renderSheet('PENDING', $validByStatus['PENDING']);
$renderSheet('CANCELLED', $validByStatus['CANCELLED']);

// REJECTS sheet
if (!empty($rejects)) {
    $rejData = [];
    foreach ($rejects as $rej) {
        $rejData[] = [
            'ID' => (string)($rej['row']['id'] ?? ''),
            'Customer' => (string)($rej['row']['customer'] ?? ''),
            'Total' => (string)($rej['row']['total'] ?? ''),
            'Date' => (string)($rej['row']['date'] ?? ''),
            'Status' => (string)($rej['row']['status'] ?? ''),
            'Reason' => (string)($rej['reason'] ?? ''),
        ];
    }
    $writer->addSheet('REJECTS')->writeData($rejData, 'REJECTS', true, [
        'headerStyle' => [
            'font' => ['bold' => true],
        ],
    ]);
} else {
    $writer->addSheet('REJECTS')->writeData([], 'REJECTS', true, [
        'headerStyle' => [
            'font' => ['bold' => true],
        ],
    ]);
}

$writer->setFileName('orders_report');
try {
    $saved = $writer->save($xlsxPath, 'Xlsx');
} catch (Throwable $e) {
    $log('WARN', 'Primary path locked, retrying with timestamped name: ' . $e->getMessage());
    $alt = $outDir . '/orders_report_' . date('Ymd_His') . '.xlsx';
    $saved = $writer->save($alt, 'Xlsx');
}
if (!is_file($saved)) {
    throw new ExcelException('Failed to save orders_report.xlsx');
}

$log('INFO', 'Report generated at ' . $saved);

// Optional: verify by loading and reporting sheet counts
$reader = Excel::load($saved);
$sheetNames = $reader->getSheetNames();
$log('INFO', 'Sheets: ' . implode(', ', $sheetNames));
$reader->free();

// --- Helpers ---
/**
 * @param array<int,array<int,mixed>> $batch
 * @param array<int,string> $allowedStatuses
 * @param array<int,bool> $seenIds
 * @param array<string,array<int,array<string,mixed>>> $validByStatus
 * @param array<int,array<string,mixed>> $rejects
 * @param callable $log
 * @return void
 */
function processBatch(
    array $batch,
    array $allowedStatuses,
    array &$seenIds,
    array &$validByStatus,
    array &$rejects,
    callable $log
): void {
    foreach ($batch as $i => $row) {
        [$id, $customer, $total, $date, $status] = $row;

        // Normalize
        $idNorm = is_numeric($id) ? (int)$id : null;
        $custNorm = is_string($customer) ? trim($customer) : '';
        $totalNorm = is_numeric($total) ? (float)$total : null;
        $dateNorm = is_string($date) ? trim($date) : '';
        $statusNorm = is_string($status) ? strtoupper(trim($status)) : '';

        $reason = null;
        if ($idNorm === null || $idNorm <= 0) {
            $reason = 'Invalid ID';
        } elseif (isset($seenIds[$idNorm])) {
            $reason = 'Duplicate ID';
        } elseif ($custNorm === '') {
            $reason = 'Empty customer';
        } elseif ($totalNorm === null || $totalNorm < 0) {
            $reason = 'Invalid total';
        } elseif (!in_array($statusNorm, $allowedStatuses, true)) {
            $reason = 'Invalid status';
        } else {
            $dt = DateTimeImmutable::createFromFormat('Y-m-d', $dateNorm);
            if (!$dt) {
                $reason = 'Invalid date';
            }
        }

        if ($reason !== null) {
            $rejects[] = [
                'row' => [
                    'id' => $id,
                    'customer' => $customer,
                    'total' => $total,
                    'date' => $date,
                    'status' => $status,
                ],
                'reason' => $reason,
            ];
            $log('WARN', 'Reject row: reason=' . $reason);
            continue;
        }

        $seenIds[$idNorm] = true;
        $validByStatus[$statusNorm][] = [
            'id' => $idNorm,
            'customer' => $custNorm,
            'total' => $totalNorm,
            'date' => $dateNorm,
            'status' => $statusNorm,
        ];
    }
}
