<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\NumberFormat;
use PhpOffice\PhpSpreadsheet\Writer\Xls;

class XlsImportProbe implements ToArray
{
    public static array $rows = [];

    public function array(array $rows): void
    {
        self::$rows = $rows;
    }
}

class XlsImportTest extends TestCase
{
    public function test_import_probe(): void
    {
        $ss = new Spreadsheet();
        $ws = $ss->getActiveSheet();
        $ws->setTitle('Types');
        $ws->setCellValue('A1', 10);
        $ws->setCellValue('B1', 2.5);
        $ws->setCellValue('C1', 'txt');
        $ws->setCellValue('D1', true);
        $ws->setCellValue('E1', false);
        $ws->setCellValue('F1', 45306); // 2024-01-15
        $ws->getStyle('F1')->getNumberFormat()->setFormatCode(NumberFormat::FORMAT_DATE_YYYYMMDD);
        $ws->setCellValue('G1', 0.5);
        $ws->getStyle('G1')->getNumberFormat()->setFormatCode(NumberFormat::FORMAT_DATE_TIME1);
        $ws->setCellValue('H1', 0.25);
        $ws->getStyle('H1')->getNumberFormat()->setFormatCode(NumberFormat::FORMAT_PERCENTAGE);
        $ws->setCellValueExplicit('I1', '#DIV/0!', DataType::TYPE_ERROR);
        $ws->setCellValue('J1', '=A1*2');
        $ws->setCellValue('C2', ' x ');
        $ws->setCellValue('A3', 1234567890123);
        $ws->setCellValue('B3', -0.1);
        $ws->setCellValue('C3', 'Ünïcode ✓');
        $path = storage_path('app/php_types.xls');
        (new Xls($ss))->save($path);

        Excel::import(new XlsImportProbe(), $path);
        file_put_contents(storage_path('app/laravel_xls_import.json'), json_encode(XlsImportProbe::$rows, JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT));
        $this->assertNotEmpty(XlsImportProbe::$rows);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
