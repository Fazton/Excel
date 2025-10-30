<?php

declare(strict_types=1);

require_once __DIR__ . '/../vendor/autoload.php';

use Fazton\ExcelReader;

$outDir = __DIR__ . DIRECTORY_SEPARATOR . 'output';
$file = $outDir . DIRECTORY_SEPARATOR . 'data.xlsx';
if (!is_file($file)) {
    echo "Missing file: {$file}. Run 01_writer_basic.php first.\n";
    exit(1);
}

$reader = ExcelReader::load($file)
    ->setColumns(['A' => 'id', 'B' => 'name', 'C' => 'flag'])
    ->skipHeader(true)
    ->startWhen('C', 'START', '=')
    ->stopWhen('C', 'STOP', '=');

$rows = $reader->getData();

echo "Rows: " . count($rows) . "\n";
foreach ($rows as $r) {
    echo "{$r['id']} | {$r['name']} | {$r['flag']}\n";
}
