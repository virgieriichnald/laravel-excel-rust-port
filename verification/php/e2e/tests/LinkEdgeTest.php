<?php
namespace Tests;

use Maatwebsite\Excel\Columns\Hyperlink;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class LinkEdgeExport implements FromArray, WithColumns
{
    public function array(): array
    {
        return [
            ['site' => 'relative/path.html'],
            ['site' => 'internal:Sheet1!A1'],
            ['site' => 'mailto:a@b.test'],
            ['site' => 'file:///C:/x.txt'],
            ['site' => 'https://' . str_repeat('a', 2100)],
            ['site' => 'https://ok.test/?q=ü'],
        ];
    }

    public function columns(): array
    {
        return [Hyperlink::make('Site', 'site')];
    }
}

class LinkEdgeTest extends TestCase
{
    public function test_write_link_edge_file(): void
    {
        $path = storage_path('app/php_link_edges.xlsx');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new LinkEdgeExport(), E::XLSX));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
