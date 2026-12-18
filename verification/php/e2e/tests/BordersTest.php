<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithStyles;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

class BorderedExport implements FromArray, WithStyles
{
    public function array(): array
    {
        $rows = [];
        for ($r = 0; $r < 10; $r++) {
            $row = [];
            for ($c = 0; $c < 10; $c++) { $row[] = $r * 10 + $c + 1; }
            $rows[] = $row;
        }
        return $rows;
    }

    public function styles(Worksheet $sheet): ?array
    {
        return [
            'A1:C3' => ['borders' => ['allBorders' => ['borderStyle' => 'thin', 'color' => ['rgb' => 'FFFF0000']], 'inside' => ['borderStyle' => 'dashed']]],
            'E1:G4' => ['borders' => ['outline' => ['borderStyle' => 'medium', 'color' => ['rgb' => 'FF00FF00']]]],
            'B2' => ['borders' => ['top' => ['borderStyle' => 'double']]],
            'H1:I2' => ['borders' => ['allBorders' => ['borderStyle' => 'thin'], 'top' => ['borderStyle' => 'thick', 'color' => ['rgb' => 'FF0000FF']]]],
            'K5:L5' => ['borders' => ['outline' => ['borderStyle' => 'dotted']]],
            'A5:B6' => ['borders' => ['horizontal' => ['borderStyle' => 'mediumDashed'], 'vertical' => ['borderStyle' => 'hair']]],
            'D7' => ['borders' => ['left' => ['borderStyle' => 'none']]],
            'J1:J3' => ['numberFormat' => ['formatCode' => '0.000']],
            10 => ['borders' => ['bottom' => ['borderStyle' => 'slantDashDot']]],
        ];
    }
}

class BordersTest extends TestCase
{
    public function test_write_php_bordered_file(): void
    {
        $path = storage_path('app/php_borders.xlsx');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new BorderedExport(), \Maatwebsite\Excel\Excel::XLSX));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
