<?php

declare(strict_types=1);

require_once __DIR__ . '/../../vendor/autoload.php';

use PHPUnit\Framework\TestCase;
use Fazton\ExcelWriter;
use Fazton\ExcelException;

final class ExcelWriterTest extends TestCase
{
    private string $tmpDir;

    protected function setUp(): void
    {
        $this->tmpDir = sys_get_temp_dir() . DIRECTORY_SEPARATOR . 'excel_writer_' . uniqid();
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

    public function testCreateSetsDefaultSheetTitle(): void
    {
        $writer = ExcelWriter::create();
        // Write minimal content and save, then read sheet title via PhpSpreadsheet
        $path = $this->tmpDir . DIRECTORY_SEPARATOR . 'default.xlsx';
        $writer->writeData([["A", "B"], [1, 2]], includeHeaders: false);
        $writer->save($path, 'Xlsx');

        $xlsxReader = new PhpOffice\PhpSpreadsheet\Reader\Xlsx();
        $spreadsheet = $xlsxReader->load($path);
        $this->assertSame('Sheet1', $spreadsheet->getActiveSheet()->getTitle());
    }

    public function testAddSheetAndSwitchActive(): void
    {
        $writer = ExcelWriter::create();
        $writer->addSheet('Datos')->setActiveSheet('Sheet1');
        $path = $this->tmpDir . DIRECTORY_SEPARATOR . 'sheets.xlsx';
        $writer->save($path, 'Xlsx');

        $xlsxReader = new PhpOffice\PhpSpreadsheet\Reader\Xlsx();
        $spreadsheet = $xlsxReader->load($path);
        $this->assertSame(['Sheet1', 'Datos'], $spreadsheet->getSheetNames());
        $this->assertSame('Sheet1', $spreadsheet->getActiveSheet()->getTitle());
    }

    public function testWriteDataAssociativeWithHeadersAndFormats(): void
    {
        $writer = ExcelWriter::create();
        $data = [
            ['name' => 'Alice', 'age' => 30, 'salary' => 1234.56],
            ['name' => 'Bob', 'age' => 28, 'salary' => 789.1],
        ];
        $writer->writeData($data, includeHeaders: true, options: [
            'columnFormats' => [
                'C' => PhpOffice\PhpSpreadsheet\Style\NumberFormat::FORMAT_NUMBER_00,
            ],
            'headerStyle' => [
                'font' => ['bold' => true],
                'alignment' => ['horizontal' => PhpOffice\PhpSpreadsheet\Style\Alignment::HORIZONTAL_CENTER],
            ],
        ]);
        $path = $this->tmpDir . DIRECTORY_SEPARATOR . 'assoc.xlsx';
        $writer->save($path, 'Xlsx');

        $xlsxReader = new PhpOffice\PhpSpreadsheet\Reader\Xlsx();
        $xlsxReader->setReadDataOnly(false);
        $spreadsheet = $xlsxReader->load($path);
        $sheet = $spreadsheet->getActiveSheet();
        $this->assertSame('name', $sheet->getCell('A1')->getValue());
        $this->assertSame('age', $sheet->getCell('B1')->getValue());
        $this->assertSame('salary', $sheet->getCell('C1')->getValue());
        $this->assertSame('Alice', $sheet->getCell('A2')->getValue());
        $this->assertSame(30, $sheet->getCell('B2')->getValue());
        $this->assertSame(1234.56, $sheet->getCell('C2')->getValue());
        $this->assertTrue($sheet->getStyle('A1')->getFont()->getBold());
        $this->assertSame(PhpOffice\PhpSpreadsheet\Style\Alignment::HORIZONTAL_CENTER, $sheet->getStyle('A1')->getAlignment()->getHorizontal());
    }

    public function testWriteDataNumericWithHeaders(): void
    {
        $writer = ExcelWriter::create();
        $data = [
            ['Col1', 'Col2'],
            [10, 20],
            [30, 40],
        ];
        $writer->writeData($data, includeHeaders: true);
        $path = $this->tmpDir . DIRECTORY_SEPARATOR . 'numeric.xlsx';
        $writer->save($path, 'Xlsx');

        $xlsxReader = new PhpOffice\PhpSpreadsheet\Reader\Xlsx();
        $spreadsheet = $xlsxReader->load($path);
        $sheet = $spreadsheet->getActiveSheet();
        $this->assertSame('Col1', $sheet->getCell('A1')->getValue());
        $this->assertSame('Col2', $sheet->getCell('B1')->getValue());
        $this->assertSame(10, $sheet->getCell('A2')->getValue());
        $this->assertSame(20, $sheet->getCell('B2')->getValue());
    }

    public function testMergeCellsAutoFilterAndAutoSize(): void
    {
        $writer = ExcelWriter::create();
        $writer->writeData([
            ['H1', 'H2', 'H3'],
            [1, 2, 3],
            [4, 5, 6],
        ], includeHeaders: true);
        $writer->mergeCells('A1:C1')->setAutoFilter('A1:C3')->autoSizeColumns(1, 3);
        $path = $this->tmpDir . DIRECTORY_SEPARATOR . 'merge_filter.xlsx';
        $writer->save($path, 'Xlsx');

        $xlsxReader = new PhpOffice\PhpSpreadsheet\Reader\Xlsx();
        $spreadsheet = $xlsxReader->load($path);
        $sheet = $spreadsheet->getActiveSheet();
        $this->assertNotEmpty($sheet->getMergeCells());
        $this->assertArrayHasKey('A1:C1', $sheet->getMergeCells());
    }

    public function testSetCellApplyStyleAndNumberFormat(): void
    {
        $writer = ExcelWriter::create();
        $writer->setCell('B3', 123.456, ['font' => ['italic' => true]], PhpOffice\PhpSpreadsheet\Style\NumberFormat::FORMAT_NUMBER_00);
        $path = $this->tmpDir . DIRECTORY_SEPARATOR . 'cell_style.xlsx';
        $writer->save($path, 'Xlsx');

        $xlsxReader = new PhpOffice\PhpSpreadsheet\Reader\Xlsx();
        $spreadsheet = $xlsxReader->load($path);
        $style = $spreadsheet->getActiveSheet()->getStyle('B3');
        $this->assertTrue($style->getFont()->getItalic());
        $this->assertSame(PhpOffice\PhpSpreadsheet\Style\NumberFormat::FORMAT_NUMBER_00, $style->getNumberFormat()->getFormatCode());
    }

    public function testWriteHtmlSimpleTableWithRowspanColspan(): void
    {
        $writer = ExcelWriter::create();
        $html = '<table><tr><th>H1</th><th>H2</th></tr><tr><td rowspan="2">A</td><td>B</td></tr><tr><td>C</td></tr></table>';
        $writer->writeHtml($html);
        $path = $this->tmpDir . DIRECTORY_SEPARATOR . 'html.xlsx';
        $writer->save($path, 'Xlsx');

        $xlsxReader = new PhpOffice\PhpSpreadsheet\Reader\Xlsx();
        $spreadsheet = $xlsxReader->load($path);
        $sheet = $spreadsheet->getActiveSheet();
        $this->assertSame('H1', $sheet->getCell('A1')->getValue());
        $this->assertSame('H2', $sheet->getCell('B1')->getValue());
        $this->assertSame('A', $sheet->getCell('A2')->getValue());
        $this->assertSame('B', $sheet->getCell('B2')->getValue());
        $this->assertSame('C', $sheet->getCell('B3')->getValue());
        $this->assertArrayHasKey('A2:A3', $sheet->getMergeCells());
    }

    public function testWriteHtmlInvalidThrows(): void
    {
        $this->expectException(ExcelException::class);
        $writer = ExcelWriter::create();
        $writer->writeHtml('<div>No table</div>');
    }

    public function testSaveAllSupportedFormats(): void
    {
        $writer = ExcelWriter::create();
        $writer->writeData([
            ['H1', 'H2'],
            [1, 2],
        ], includeHeaders: true);

        $xlsx = $this->tmpDir . DIRECTORY_SEPARATOR . 'file.xlsx';
        $csv  = $this->tmpDir . DIRECTORY_SEPARATOR . 'file.csv';
        $html = $this->tmpDir . DIRECTORY_SEPARATOR . 'file.html';
        $xls  = $this->tmpDir . DIRECTORY_SEPARATOR . 'file.xls';

        $writer->save($xlsx, 'Xlsx');
        $writer->save($csv,  'Csv');
        $writer->save($html, 'Html');
        $writer->save($xls,  'Xls');

        $this->assertFileExists($xlsx);
        $this->assertFileExists($csv);
        $this->assertFileExists($html);
        $this->assertFileExists($xls);
        $this->assertGreaterThan(0, filesize($xlsx));
        $this->assertGreaterThan(0, filesize($csv));
        $this->assertGreaterThan(0, filesize($html));
        $this->assertGreaterThan(0, filesize($xls));
    }
}
