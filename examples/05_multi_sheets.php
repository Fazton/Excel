<?php

declare(strict_types=1);

require_once __DIR__ . '/../vendor/autoload.php';

use Fazton\ExcelWriter;

$outDir = __DIR__ . DIRECTORY_SEPARATOR . 'output';
if (!is_dir($outDir)) {
    mkdir($outDir, 0777, true);
}

$writer = ExcelWriter::create();

$writer->writeData([
    ['A', 'B'],
    [1, 2],
], 'Sheet1', true);

$writer->addSheet('Second');
$writer->writeData([
    ['X', 'Y'],
    [3, 4],
], 'Second', true);

$path = $outDir . DIRECTORY_SEPARATOR . 'multi.xlsx';
$writer->save($path, 'Xlsx');

echo "Saved: {$path}\n";
