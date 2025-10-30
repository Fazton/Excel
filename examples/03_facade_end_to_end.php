<?php

declare(strict_types=1);

require_once __DIR__ . '/../vendor/autoload.php';

use Fazton\Excel;

$outDir = __DIR__ . DIRECTORY_SEPARATOR . 'output';
if (!is_dir($outDir)) {
    mkdir($outDir, 0777, true);
}

$path = $outDir . DIRECTORY_SEPARATOR . 'facade.xlsx';

$writer = Excel::create();
$writer->writeData([
    ['C1', 'C2'],
    ['X', 10],
    ['Y', 20],
], includeHeaders: true);
$writer->save($path, 'Xlsx');

$reader = Excel::load($path);
$data = $reader->getData();

echo "Saved and read: {$path}\n";
foreach ($data as $row) {
    echo implode(' | ', [$row['A'], $row['B']]) . "\n";
}
