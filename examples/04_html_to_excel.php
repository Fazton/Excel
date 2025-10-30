<?php

declare(strict_types=1);

require_once __DIR__ . '/../vendor/autoload.php';

use Fazton\ExcelWriter;

$outDir = __DIR__ . DIRECTORY_SEPARATOR . 'output';
if (!is_dir($outDir)) {
    mkdir($outDir, 0777, true);
}

$writer = ExcelWriter::create();

$html = '<table><tr><th>H1</th><th>H2</th></tr><tr><td rowspan="2">A</td><td>B</td></tr><tr><td>C</td></tr></table>';
$writer->writeHtml($html);

$path = $outDir . DIRECTORY_SEPARATOR . 'html.xlsx';
$writer->save($path, 'Xlsx');

echo "Saved: {$path}\n";
