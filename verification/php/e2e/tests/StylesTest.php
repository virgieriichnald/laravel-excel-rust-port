<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithColumnFormatting;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithStyles;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;

class StyledExport implements FromArray, WithHeadings, WithStyles, WithColumnFormatting
{
    public function array(): array { return [[1234.5, 'x'], [7]]; }
    public function headings(): array { return ['Price', 'Note']; }
    public function columnFormats(): array { return ['A' => '#,##0.00']; }
    public function styles(Worksheet $sheet): ?array
    {
        return [
            'A1:B1' => ['font' => ['bold' => true], 'fill' => ['fillType' => 'solid', 'startColor' => ['rgb' => 'FFFFFF00']]],
            2 => ['alignment' => ['horizontal' => 'center', 'wrapText' => true]],
            'C3:E5' => ['font' => ['italic' => true, 'size' => 14, 'color' => ['rgb' => 'FFFF0000']]],
            'A1' => ['font' => ['bold' => false]],
        ];
    }
}

class StylesTest extends TestCase
{
    public function test_write_php_styled_file(): void
    {
        $path = storage_path('app/php_styled.xlsx');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new StyledExport(), \Maatwebsite\Excel\Excel::XLSX));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
