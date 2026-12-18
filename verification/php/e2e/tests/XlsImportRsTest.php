<?php
namespace Tests;

use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class RsImportProbe implements \Maatwebsite\Excel\Concerns\ToArray
{
    public static array $sheets = [];

    public function array(array $rows): void
    {
        self::$sheets[] = $rows;
    }
}

class XlsImportRsTest extends TestCase
{
    public function test_import_rust_file(): void
    {
        RsImportProbe::$sheets = [];
        Excel::import(new RsImportProbe(), storage_path('app/rs_export.xls'));
        file_put_contents(storage_path('app/laravel_rs_import.json'), json_encode(RsImportProbe::$sheets, JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT));
        $this->assertNotEmpty(RsImportProbe::$sheets);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
