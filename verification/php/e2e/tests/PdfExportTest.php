<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class PdfProbeExport implements FromArray
{
    public function array(): array
    {
        return [['Name', 3], ['Ann', null]];
    }
}

class PdfExportTest extends TestCase
{
    public function test_write_pdf(): void
    {
        $path = storage_path('app/php_export_pdf.pdf');
        file_put_contents($path, Excel::raw(new PdfProbeExport(), E::DOMPDF));
        $this->assertFileExists($path);
        $this->assertStringStartsWith('%PDF-', file_get_contents($path));
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
