<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithDrawings;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;
use PhpOffice\PhpSpreadsheet\Worksheet\Drawing;

class DrawingProbeExport implements FromArray, WithDrawings
{
    public function array(): array
    {
        return [['Name', 'Qty'], ['Ann', 3]];
    }

    public function drawings(): array
    {
        $img = storage_path('app/drawing_probe.png');
        $a = new Drawing();
        $a->setName('A');
        $a->setPath($img);
        $a->setCoordinates('B2');
        $a->setOffsetX(5);
        $a->setOffsetY(3);
        $a->setWidth(40);
        $b = new Drawing();
        $b->setPath($img);
        $b->setCoordinates('D5');
        $c = new Drawing();
        $c->setPath($img);
        $c->setCoordinates('F1');
        $c->setHeight(24);
        return [$a, $b, $c];
    }
}

class DrawingExportTest extends TestCase
{
    public function test_write_drawings(): void
    {
        $path = storage_path('app/php_drawings.xlsx');
        file_put_contents($path, Excel::raw(new DrawingProbeExport(), E::XLSX));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
