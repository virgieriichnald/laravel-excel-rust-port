<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use Maatwebsite\Excel\Concerns\WithTitle;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class HtmlSheetA implements FromArray, WithTitle
{
    public function array(): array
    {
        return [
            ['Name', 'Qty', 'Note'],
            ['Ann & "Co"', 3, "line1\nline2"],
            [null, 0.5, ''],
            ['x <y>', true, 'z'],
        ];
    }

    public function title(): string
    {
        return 'Sheet A';
    }
}

class HtmlSheetB implements FromArray, WithTitle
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

class HtmlSingle implements FromArray
{
    public function array(): array
    {
        return [['Name', 'Qty'], ['Ann', 3], [null, 0.5], ['x <y>', true]];
    }
}

class HtmlBook implements WithMultipleSheets, \Maatwebsite\Excel\Concerns\Export
{
    public function sheets(): array
    {
        return [new HtmlSheetA(), new HtmlSheetB()];
    }
}

class HtmlExportTest extends TestCase
{
    public function test_write_html_file(): void
    {
        $path = storage_path('app/php_export.html');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new HtmlBook(), E::HTML));
        $this->assertFileExists($path);
    }

    public function test_write_single_sheet_html_file(): void
    {
        $path = storage_path('app/php_single.html');
        file_put_contents($path, Excel::raw(new HtmlSingle(), E::HTML));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
