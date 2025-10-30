<?php

declare(strict_types=1);

require_once __DIR__ . '/../../vendor/autoload.php';

use PHPUnit\Framework\TestCase;
use Fazton\Excel;

final class ExcelFacadeTest extends TestCase
{
    private string $tmpDir;

    protected function setUp(): void
    {
        $this->tmpDir = sys_get_temp_dir() . DIRECTORY_SEPARATOR . 'excel_facade_' . uniqid();
        if (!is_dir($this->tmpDir)) {
            mkdir($this->tmpDir, 0777, true);
        }
    }

    protected function tearDown(): void
    {
        if (is_dir($this->tmpDir)) {
            foreach (glob($this->tmpDir . DIRECTORY_SEPARATOR . '*') ?: [] as $f) {
                @unlink($f);
            }
            @rmdir($this->tmpDir);
        }
    }

    public function testCreateReturnsWriterAndCanSaveXlsx(): void
    {
        $writer = Excel::create();
        $writer->writeData([
            ['N', 'V'],
            ['A', 1],
            ['B', 2],
        ], includeHeaders: true);
        $path = $this->tmpDir . DIRECTORY_SEPARATOR . 'facade.xlsx';
        $writer->save($path, 'Xlsx');
        $this->assertFileExists($path);
    }

    public function testLoadReturnsReaderAndCanReadSavedData(): void
    {
        $writer = Excel::create();
        $writer->writeData([
            ['C1', 'C2'],
            ['X', 10],
            ['Y', 20],
        ], includeHeaders: true);
        $path = $this->tmpDir . DIRECTORY_SEPARATOR . 'facade_read.xlsx';
        $writer->save($path, 'Xlsx');

        $reader = Excel::load($path);
        $data = $reader->getData();
        $this->assertSame([
            ['A' => 'C1', 'B' => 'C2'],
            ['A' => 'X',  'B' => '10'],
            ['A' => 'Y',  'B' => '20'],
        ], $data);
        $this->assertSame(3, $reader->getRowCount());
        $this->assertSame(2, $reader->getColumnCount());
    }
}
