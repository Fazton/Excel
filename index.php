<?php

declare(strict_types=1);

require_once __DIR__ . '/vendor/autoload.php';

use Fazton\Excel;

function println(string $msg): void
{
    echo $msg . PHP_EOL;
}

function section(string $title): void
{
    println('--- ' . $title . ' ---');
}

function printRow(array $row, string $prefix = 'Row'): void
{
    println($prefix . ': ' . json_encode($row, JSON_UNESCAPED_UNICODE));
}

function generatePerfData(int $rows): array
{
    $data = [['Name', 'Age', 'Phone', 'DOB', 'Amount', 'Created']];
    for ($i = 1; $i <= $rows; $i++) {
        $name = 'User ' . $i;
        $age = ($i % 60) + 18;
        $phone = '555-' . str_pad((string)($i % 10000), 4, '0', STR_PAD_LEFT);
        // Excel date serial for DOB (roughly within a range)
        $dobExcel = 40000 + ($i % 5000);
        $amount = '$' . (($i % 1000) . '.' . str_pad((string)($i % 100), 2, '0', STR_PAD_LEFT));
        $created = date('Y-m-d H:i:s', 1700000000 + $i * 60);
        $data[] = [$name, $age, $phone, $dobExcel, $amount, $created];
    }
    return $data;
}

println('== Excel wrapper tests ==');

$start = microtime(true);
$memStart = memory_get_usage(true);

// Sample data
$data = [
    ['Name', 'Age', 'Phone'],
    ['John Doe', 30, '555-1234'],
    ['Jane Smith', 25, '555-5678'],
    ['Mark Blue', 41, '555-9999'],
];

$xlsxPath = __DIR__ . '/test_output.xlsx';
$csvPath = __DIR__ . '/test_output.csv';

section('Write Xlsx/CSV Patients');
// Write Xlsx
Excel::create()
    ->addSheet('Patients')
    ->writeData($data, null, true)
    ->save($xlsxPath, 'Xlsx');
println('Wrote Xlsx: ' . $xlsxPath);

// Write CSV
Excel::create()
    ->writeData($data, null, true)
    ->save($csvPath, 'Csv');
println('Wrote Csv: ' . $csvPath);

section('Read Xlsx basic (Patients)');
$rows = Excel::load($xlsxPath)
    ->setSheet('Patients')
    ->skipHeader(true)
    ->getData();
println('Rows count: ' . count($rows));
if (!empty($rows)) {
    printRow($rows[0], 'First');
}

section('Read CSV with column mapping');
// Read CSV with columns mapping
$columns = [
    'A' => ['name' => 'name', 'type' => 'string'],
    'B' => ['name' => 'age', 'type' => 'number'],
    'C' => ['name' => 'phone', 'type' => 'string'],
];

$countIter = 0;
Excel::load($csvPath)
    ->setColumns($columns)
    ->skipHeader(true)
    ->eachRow(function (array $row) use (&$countIter): void {
        $countIter++;
    });
println('Iterated CSV rows: ' . $countIter);

section('Write MixedTypes sheet');
// Mixed types dataset to exercise type parsing and filters
$mixedData = [
    ['Appointment', 'Patient Name', 'DOB', 'Account', 'Amount', 'Created'],
    ['Appointment A', 'John Doe', 45123, 1001, '$123.45', '2025-10-29 10:15:00'],
    ['Appointment B', 'Jane Smith', '1999-01-01', '2002', '€987,65', '2025-10-29 11:00:00'],
    ['-', 'N/A', '', '', '', ''],
    ['', 'Total', '', '', '', ''],
];

$mixedPath = __DIR__ . '/mixed_output.xlsx';
Excel::create()
    ->addSheet('MixedTypes')
    ->writeData($mixedData, null, true)
    ->save($mixedPath, 'Xlsx');
println('Wrote MixedTypes: ' . $mixedPath);

section('Read MixedTypes with mapping, filters, excludeEmpty');
$mixedColumns = [
    'A' => ['name' => 'appointment', 'type' => 'string'],
    'B' => ['name' => 'patient_name', 'type' => 'string'],
    'C' => ['name' => 'birth_date', 'type' => 'date', 'format' => 'Y-m-d'],
    'D' => ['name' => 'account', 'type' => 'number'],
    'E' => ['name' => 'amount', 'type' => 'currency'],
    'F' => ['name' => 'created', 'type' => 'datetime', 'format' => 'Y-m-d H:i:s'],
];

$mixedProcessed = Excel::load($mixedPath)
    ->setSheet('MixedTypes')
    ->setColumns($mixedColumns)
    ->skipHeader(true)
    ->startWhen('A', 'Appointment', 'contains')
    ->stopWhen('B', 'Total', 'starts_with')
    ->excludeEmpty(true, ['-', 'N/A'])
    ->getData();
println('MixedTypes processed rows: ' . count($mixedProcessed));
foreach (array_slice($mixedProcessed, 0, 2) as $i => $row) {
    printRow($row, 'Sample ' . ($i + 1));
}

section('Chunk processing (CSV Patients)');
// Chunk processing
$chunkBatches = 0;
Excel::load($csvPath)
    ->skipHeader(true)
    ->chunk(2, function (array $chunk) use (&$chunkBatches): void {
        $chunkBatches++;
    });
println('Chunk batches (size=2): ' . $chunkBatches);

section('Sheet info & counts (MixedTypes)');
$names = Excel::load($mixedPath)->getSheetNames();
println('Sheet names: ' . implode(', ', $names));

// Row/Column counts
$rowCount = Excel::load($mixedPath)->setSheet('MixedTypes')->getRowCount();
$colCount = Excel::load($mixedPath)->setSheet('MixedTypes')->getColumnCount();
println('Row count: ' . $rowCount . ' | Column count: ' . $colCount);

section('Read and re-export (MixedTypes → reexport)');
$reexportPath = __DIR__ . '/mixed_reexport.xlsx';
$dataToReexport = Excel::load($mixedPath)
    ->setSheet('MixedTypes')
    ->getData();
Excel::create()
    ->addSheet('Reexport')
    ->writeData($dataToReexport, null, false)
    ->save($reexportPath, 'Xlsx');
println('Reexported to: ' . $reexportPath);

section('Performance test with 20k rows');
$rowsCountPerf = 20000;
$perfData = generatePerfData($rowsCountPerf);
$perfXlsx = __DIR__ . '/perf20k.xlsx';
$perfCsv = __DIR__ . '/perf20k.csv';

// Write XLSX perf
$t0 = microtime(true);
$m0 = memory_get_usage(true);
Excel::create()->addSheet('Perf')->writeData($perfData, null, true)->save($perfXlsx, 'Xlsx');
$twX = round((microtime(true) - $t0) * 1000, 2);
$mwX = (memory_get_usage(true) - $m0);
println('Write XLSX 20k: ' . $twX . 'ms, mem+ ' . $mwX);

// Write CSV perf
$t1 = microtime(true);
$m1 = memory_get_usage(true);
Excel::create()->writeData($perfData, null, true)->save($perfCsv, 'Csv');
$twC = round((microtime(true) - $t1) * 1000, 2);
$mwC = (memory_get_usage(true) - $m1);
println('Write CSV 20k: ' . $twC . 'ms, mem+ ' . $mwC);
unset($perfData);

// Read getData XLSX perf
$t2 = microtime(true);
$m2 = memory_get_usage(true);
$rowsAll = Excel::load($perfXlsx)->setSheet('Perf')->skipHeader(true)->getData();
$trGet = round((microtime(true) - $t2) * 1000, 2);
$mrGet = (memory_get_usage(true) - $m2);
println('Read getData XLSX 20k: ' . $trGet . 'ms, rows=' . count($rowsAll) . ', mem+ ' . $mrGet);
unset($rowsAll);

// Iterate eachRow XLSX perf
$t3 = microtime(true);
$m3 = memory_get_usage(true);
$countRows = 0;
$sumAges = 0;
Excel::load($perfXlsx)->setSheet('Perf')->skipHeader(true)->eachRow(function (array $row) use (&$countRows, &$sumAges): void {
    $countRows++;
    $age = $row['B'] ?? ($row['age'] ?? null);
    $sumAges += is_numeric($age) ? (int)$age : 0;
});
$trIter = round((microtime(true) - $t3) * 1000, 2);
$mrIter = (memory_get_usage(true) - $m3);
println('Iterate eachRow XLSX 20k: ' . $trIter . 'ms, rows=' . $countRows . ', mem+ ' . $mrIter);

// Chunk XLSX perf
$t4 = microtime(true);
$m4 = memory_get_usage(true);
$chunks = 0;
Excel::load($perfXlsx)->setSheet('Perf')->skipHeader(true)->chunk(1000, function (array $chunk) use (&$chunks): void {
    $chunks++;
});
$trChunk = round((microtime(true) - $t4) * 1000, 2);
$mrChunk = (memory_get_usage(true) - $m4);
println('Chunk(1000) XLSX 20k: ' . $trChunk . 'ms, chunks=' . $chunks . ', mem+ ' . $mrChunk);

// Iterate CSV perf
$t5 = microtime(true);
$m5 = memory_get_usage(true);
$countCsv = 0;
Excel::load($perfCsv)->skipHeader(true)->eachRow(function (array $row) use (&$countCsv): void {
    $countCsv++;
});
$trCsvIter = round((microtime(true) - $t5) * 1000, 2);
$mrCsvIter = (memory_get_usage(true) - $m5);
println('Iterate eachRow CSV 20k: ' . $trCsvIter . 'ms, rows=' . $countCsv . ', mem+ ' . $mrCsvIter);

$duration = round((microtime(true) - $start) * 1000, 2);
$memUsed = (memory_get_usage(true) - $memStart);
println('Duration(ms): ' . $duration);
println('Memory used(bytes): ' . $memUsed);

println('== Done ==');
