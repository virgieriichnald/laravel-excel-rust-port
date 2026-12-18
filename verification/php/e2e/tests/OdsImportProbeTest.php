<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class OdsProbeImport implements ToArray
{
    public function array(array $array): void
    {
        self::$last = $array;
    }
    public static $last = null;
}

class OdsImportProbeTest extends TestCase
{
    public function test_probe(): void
    {
        $dir = storage_path('app');
        $out = [];
        foreach (['php_export.ods', 'php_formulas.ods'] as $f) {
            $path = $dir . '/' . $f;
            OdsProbeImport::$last = null;
            Excel::import(new OdsProbeImport(), $path, null, E::ODS);
            $out[$f] = OdsProbeImport::$last;
        }
        file_put_contents($dir . '/laravel_ods_import.json', json_encode($out, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE));
        $this->assertTrue(true);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
