<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithColumnWidths;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use Maatwebsite\Excel\Concerns\WithTitle;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class SalesSheet implements FromArray, WithTitle
{
    public function title(): string
    {
        return 'Sales';
    }

    public function array(): array
    {
        return [
            ['Month', 'Sales', 'Note'],
            ['Jan', 10, true],
            ['Feb', 2.5, false],
            [str_repeat('x', 9000), -1234567.5, '€' . str_repeat('€', 4999)],
            ['', 0, null],
            ['=B2*2', 'Ünïcode ✓', 'tab	here'],
        ];
    }
}

class SecondSheet implements FromArray, WithTitle, WithColumnWidths
{
    public function title(): string
    {
        return 'Second';
    }

    public function array(): array
    {
        return [[1, 2], ['a', 'b']];
    }

    public function columnWidths(): array
    {
        return ['A' => 20.0];
    }
}

class XlsProbeExport implements WithMultipleSheets, \Maatwebsite\Excel\Concerns\Export
{
    public function sheets(): array
    {
        return [new SalesSheet(), new SecondSheet()];
    }
}

class XlsExportTest extends TestCase
{
    public function test_write_xls(): void
    {
        $path = storage_path('app/php_export.xls');
        file_put_contents($path, Excel::raw(new XlsProbeExport(), E::XLS));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
