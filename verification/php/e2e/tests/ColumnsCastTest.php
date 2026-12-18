<?php
namespace Tests;

use Maatwebsite\Excel\Columns\Date;
use Maatwebsite\Excel\Columns\Number;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class CastExport implements FromArray, WithColumns
{
    public function array(): array
    {
        return [
            ['d' => 45292.75, 'n' => 1e30],
            ['d' => '2024-01-15', 'n' => -1e30],
            ['d' => '2024-01-15 10:30:00', 'n' => 2.9],
            ['d' => 'abc', 'n' => NAN],
            ['d' => '2024-02-30', 'n' => 'INF'],
        ];
    }
    public function columns(): array
    {
        return [Date::make('D', 'd'), Number::make('N', 'n')];
    }
}

class ColumnsCastTest extends TestCase
{
    public function test_write_cast_file(): void
    {
        $path = storage_path('app/php_cast.xlsx');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new CastExport(), \Maatwebsite\Excel\Excel::XLSX));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
