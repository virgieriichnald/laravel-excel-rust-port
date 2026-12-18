<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use Maatwebsite\Excel\Concerns\WithPageBreaks;
use Maatwebsite\Excel\Concerns\WithPrintArea;
use Maatwebsite\Excel\Concerns\WithTitle;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class BreaksSheetA implements FromArray, WithPageBreaks, WithPrintArea, WithTitle
{
    public function title(): string { return 'A'; }
    public function array(): array { return [[1, 2], [3, 4], [5, 6], [7, 8], [9, 10], [11, 12], [13, 14]]; }
    public function pageBreaks(): array { return [0, 3, 6, 1048576]; }
    public function printArea(): string { return 'A1:B4'; }
}

class BreaksSheetB implements FromArray, WithPrintArea, WithTitle
{
    public function title(): string { return 'B'; }
    public function array(): array { return [['a', 'b', 'c'], ['d', 'e', 'f']]; }
    public function printArea(): string { return 'B2:C3'; }
}

class BreaksSheetC implements FromArray, WithPageBreaks, WithTitle
{
    public function title(): string { return 'C'; }
    public function array(): array { return array_map(fn ($i) => [$i], range(1, 1200)); }
    public function pageBreaks(): array { return range(1, 1101); }
}

class BreaksBook implements WithMultipleSheets, \Maatwebsite\Excel\Concerns\Export
{
    public function sheets(): array
    {
        return [new BreaksSheetA(), new BreaksSheetB(), new BreaksSheetC()];
    }
}

class BreaksTest extends TestCase
{
    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }

    public function test_write_breaks(): void
    {
        $bytes = Excel::raw(new BreaksBook(), \Maatwebsite\Excel\Excel::XLSX);
        file_put_contents(__DIR__ . '/../php_breaks.xlsx', $bytes);
        $this->assertGreaterThan(0, strlen($bytes));
    }
}
