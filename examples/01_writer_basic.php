<?php

declare(strict_types=1);

require_once __DIR__ . '/../vendor/autoload.php';

use Fazton\ExcelWriter;

$outDir = __DIR__ . DIRECTORY_SEPARATOR . 'output';
if (!is_dir($outDir)) {
    mkdir($outDir, 0777, true);
}

$writer = ExcelWriter::create();

$data = [
    ['ID', 'NAME', 'FLAG'],
    [1, 'FOO', 'START'],
    [2, 'BAR', ''],
    [3, '', 'STOP'],
];

$writer->writeData($data, includeHeaders: true);
$writer->autoSizeColumns(1, 3);

$fileXlsx = $outDir . DIRECTORY_SEPARATOR . 'data.xlsx';
$fileCsv  = $outDir . DIRECTORY_SEPARATOR . 'data.csv';

$writer->save($fileXlsx, 'Xlsx');
$writer->save($fileCsv,  'Csv');

echo "Saved: {$fileXlsx}\n";
echo "Saved: {$fileCsv}\n";
