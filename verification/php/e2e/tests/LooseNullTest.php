<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\Exportable;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class LooseNullExport implements FromArray
{
    public function array(): array
    {
        return [['zero', 0, 'false', false, 'empty', '', 'zero-string', '0', 'float', 0.0, 'null', null, 'half', 1.5]];
    }
}

class LooseNullTest extends TestCase
{
    public function test_csv(): void
    {
        file_put_contents(storage_path('app/loose_null.csv'), Excel::raw(new LooseNullExport(), E::CSV));
        $this->assertFileExists(storage_path('app/loose_null.csv'));
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
