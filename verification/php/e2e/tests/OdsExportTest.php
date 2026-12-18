<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use Maatwebsite\Excel\Concerns\WithTitle;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class OdsSheetA implements FromArray, WithTitle
{
    public function array(): array
    {
        return [['Name', 'Qty', 'Note'], ['Ann & "Co"', 3, "line1\nline2"], [null, 0.5, ''], ['x <y>', true, 'z'], ['007', 1234567.25, '=1+2']];
    }

    public function title(): string
    {
        return 'Sheet A';
    }
}

class OdsSheetB implements FromArray, WithTitle
{
    public function array(): array
    {
        return [['a'], ['b']];
    }

    public function title(): string
    {
        return 'Two';
    }
}

class OdsBook implements WithMultipleSheets, \Maatwebsite\Excel\Concerns\Export
{
    public function sheets(): array
    {
        return [new OdsSheetA(), new OdsSheetB()];
    }
}

class OdsExportTest extends TestCase
{
    public function test_write_ods_file(): void
    {
        $path = storage_path('app/php_export.ods');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new OdsBook(), E::ODS));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
