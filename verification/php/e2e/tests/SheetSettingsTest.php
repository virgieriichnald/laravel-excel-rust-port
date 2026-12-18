<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use Maatwebsite\Excel\Concerns\WithPageBreaks;
use Maatwebsite\Excel\Concerns\WithPrintArea;
use Maatwebsite\Excel\Concerns\WithSheetProtection;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class SettingsSheetA implements FromArray, WithSheetProtection, WithPageBreaks, WithPrintArea
{
    public function array(): array
    {
        return [[1, 2], [3, 4], [5, 6], [7, 8], [9, 10], [11, 12], [13, 14]];
    }

    public function sheetProtection(): ?string
    {
        return 'secret';
    }

    public function pageBreaks(): array
    {
        return [3, 6];
    }

    public function printArea(): string
    {
        return 'A1:B4';
    }
}

class SettingsSheetB implements FromArray, WithSheetProtection, WithPrintArea
{
    public function array(): array
    {
        return [['a', 'b', 'c'], ['d', 'e', 'f']];
    }

    public function sheetProtection(): ?string
    {
        return null;
    }

    public function printArea(): string
    {
        return 'B2:C3';
    }
}

class SettingsBook implements WithMultipleSheets, \Maatwebsite\Excel\Concerns\Export
{
    public function sheets(): array
    {
        return [new SettingsSheetA(), new SettingsSheetB()];
    }
}

class SheetSettingsTest extends TestCase
{
    public function test_write_settings_file(): void
    {
        $path = storage_path('app/php_settings.xlsx');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new SettingsBook(), \Maatwebsite\Excel\Excel::XLSX));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }

    protected function getEnvironmentSetUp($app): void
    {
        $app['config']->set('database.default', 'testing');
        $app['config']->set('database.connections.testing', ['driver' => 'sqlite', 'database' => ':memory:']);
    }
}
