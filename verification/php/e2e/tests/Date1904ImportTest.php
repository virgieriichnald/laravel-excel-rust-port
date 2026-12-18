<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class Date1904Import implements ToArray
{
    public static array $rows = [];
    public function array(array $rows): void { self::$rows = $rows; }
}

class Date1904ImportTest extends TestCase
{
    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }

    public function test_import_1904(): void
    {
        Excel::import(new Date1904Import(), __DIR__ . '/../php_1904.xls');
        file_put_contents(__DIR__ . '/../date1904_laravel.json', json_encode(Date1904Import::$rows, JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT));
        $this->assertNotEmpty(Date1904Import::$rows);
    }
}
