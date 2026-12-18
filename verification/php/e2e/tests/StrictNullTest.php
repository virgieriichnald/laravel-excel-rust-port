<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithStrictNullComparison;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class StrictNullExport implements FromArray, WithStrictNullComparison
{
    public function array(): array
    {
        return [['zero', 0, 'false', false, 'empty', '', 'zero-string', '0', 'float', 0.0, 'null', null, 'half', 1.5]];
    }
}

class StrictNullTest extends TestCase
{
    public function test_csv(): void
    {
        file_put_contents(storage_path('app/strict_null.csv'), Excel::raw(new StrictNullExport(), E::CSV));
        $this->assertFileExists(storage_path('app/strict_null.csv'));
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
