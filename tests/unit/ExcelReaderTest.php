<?php

declare(strict_types=1);

require_once __DIR__ . '/../../vendor/autoload.php';

use PHPUnit\Framework\TestCase;
use Fazton\ExcelReader;
use Fazton\ExcelWriter;
use Fazton\ExcelException;

final class ExcelReaderTest extends TestCase
{
    private string $tmpDir;

    protected function setUp(): void
    {
        $this->tmpDir = sys_get_temp_dir() . DIRECTORY_SEPARATOR . 'excel_reader_' . uniqid();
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

    public function testLoadNonExistingFileThrows(): void
    {
        $this->expectException(ExcelException::class);
        ExcelReader::load($this->tmpDir . DIRECTORY_SEPARATOR . 'missing.xlsx');
    }

    public function testCreateWriteSaveThenLoadAndReadData(): void
    {
        $readerWriter = ExcelReader::create();
        $readerWriter->writeData([
            ['A', 'B'],
            [1, 2],
            [3, 4],
        ], includeHeaders: true);

        $xlsx = $this->tmpDir . DIRECTORY_SEPARATOR . 'rw.xlsx';
        $readerWriter->save($xlsx, 'Xlsx');

        $reader = ExcelReader::load($xlsx);
        $data = $reader->getData();
        $this->assertSame([
            ['A' => 'A', 'B' => 'B'],
            ['A' => '1', 'B' => '2'],
            ['A' => '3', 'B' => '4'],
        ], $data);
        $this->assertSame(3, $reader->getRowCount());
        $this->assertSame(2, $reader->getColumnCount());
    }

    public function testSheetNavigationCountsAndNames(): void
    {
        $rw = ExcelReader::create();
        $rw->addSheet('One')->addSheet('Two')->setActiveSheet('One');
        $xlsx = $this->tmpDir . DIRECTORY_SEPARATOR . 'sheets.xlsx';
        $rw->save($xlsx, 'Xlsx');

        $reader = ExcelReader::load($xlsx);
        $names = $reader->getSheetNames();
        $this->assertSame(['Sheet1', 'One', 'Two'], $names);
        $this->assertSame(3, $reader->getSheetCount());
        $reader->setSheet('Two');
        $this->assertSame('Two', $reader->getSheetNames()[2]);
    }

    public function testSetColumnsSkipHeaderStartStopExcludeEmpty(): void
    {
        $rw = ExcelReader::create();
        $rw->writeData([
            ['ID', 'NAME', 'FLAG'],
            [1, 'FOO', 'START'],
            [2, 'BAR', ''],
            [3, '', 'STOP'],
        ], includeHeaders: true);
        $xlsx = $this->tmpDir . DIRECTORY_SEPARATOR . 'filters.xlsx';
        $rw->save($xlsx, 'Xlsx');

        $reader = ExcelReader::load($xlsx)
            ->setColumns([
                'A' => 'id',
                'B' => 'name',
                'C' => 'flag',
            ])
            ->skipHeader(true)
            ->startWhen('C', 'START', '=')
            ->stopWhen('C', 'STOP', '=');

        $rows = $reader->getData();
        $this->assertSame([
            ['id' => '1', 'name' => 'FOO', 'flag' => 'START'],
            ['id' => '2', 'name' => 'BAR', 'flag' => ''],
        ], $rows);
    }

    public function testEachRowAndChunkIterators(): void
    {
        $rw = ExcelReader::create();
        $rw->writeData([
            ['A', 'B'],
            [1, 2],
            [3, 4],
            [5, 6],
        ], includeHeaders: true);
        $xlsx = $this->tmpDir . DIRECTORY_SEPARATOR . 'iter.xlsx';
        $rw->save($xlsx, 'Xlsx');

        $reader = ExcelReader::load($xlsx)->skipHeader(true);
        $colB = [];
        $reader->eachRow(function (array $row) use (&$colB): void {
            $colB[] = $row['B'];
        });
        $this->assertSame(['2', '4', '6'], $colB);

        $chunks = [];
        $reader->chunk(2, function (array $batch) use (&$chunks): void {
            $chunks[] = array_map(static fn($r) => $r['A'], $batch);
        });
        $this->assertCount(2, $chunks);
        $this->assertSame([['1', '3'], ['5']], $chunks);
    }

    public function testUnmergeAllCells(): void
    {
        // Create and merge using the Writer
        $writer = ExcelWriter::create();
        $writer->writeData([
            ['H1', 'H2'],
            ['A', 'B'],
            ['C', 'D'],
        ], includeHeaders: true);
        $writer->mergeCells('A1:B1');
        $xlsx = $this->tmpDir . DIRECTORY_SEPARATOR . 'merged.xlsx';
        $writer->save($xlsx, 'Xlsx');

        // Load then unmerge with Reader
        $reader = ExcelReader::load($xlsx);
        $this->assertNotEmpty((new PhpOffice\PhpSpreadsheet\Reader\Xlsx())->load($xlsx)->getActiveSheet()->getMergeCells());
        $reader->unmergeAllCells();
        // Inspect underlying spreadsheet via reflection (no save in read mode)
        $ref = new \ReflectionClass($reader);
        $prop = $ref->getProperty('spreadsheet');
        $prop->setAccessible(true);
        /** @var PhpOffice\PhpSpreadsheet\Spreadsheet $spreadsheet */
        $spreadsheet = $prop->getValue($reader);
        $this->assertEmpty($spreadsheet->getActiveSheet()->getMergeCells());
    }

    public function testColumnValidationBeyondHighestThrows(): void
    {
        $rw = ExcelReader::create();
        $rw->writeData([
            ['A', 'B'],
            [1, 2],
        ], includeHeaders: true);
        $xlsx = $this->tmpDir . DIRECTORY_SEPARATOR . 'bounds.xlsx';
        $rw->save($xlsx, 'Xlsx');

        $reader = ExcelReader::load($xlsx)->setColumns(['C' => 'extra']);
        $this->expectException(ExcelException::class);
        $reader->getData();
    }

    public function testChunkSizeMustBePositive(): void
    {
        $reader = ExcelReader::create();
        $this->expectException(ExcelException::class);
        $reader->chunk(0, function (): void {});
    }

    public function testSaveMultipleFormatsFromReaderWriteMode(): void
    {
        $rw = ExcelReader::create();
        $rw->writeData([
            ['H1', 'H2'],
            [1, 2],
        ], includeHeaders: true);
        $xlsx = $this->tmpDir . DIRECTORY_SEPARATOR . 'reader.xlsx';
        $csv  = $this->tmpDir . DIRECTORY_SEPARATOR . 'reader.csv';
        $html = $this->tmpDir . DIRECTORY_SEPARATOR . 'reader.html';
        $xls  = $this->tmpDir . DIRECTORY_SEPARATOR . 'reader.xls';
        $rw->save($xlsx, 'Xlsx');
        $rw->save($csv,  'Csv');
        $rw->save($html, 'Html');
        $rw->save($xls,  'Xls');
        $this->assertFileExists($xlsx);
        $this->assertFileExists($csv);
        $this->assertFileExists($html);
        $this->assertFileExists($xls);
    }
}
