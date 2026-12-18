<?php
namespace Tests;

use Maatwebsite\Excel\Columns\Hyperlink;
use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class LinkImporter implements ToArray, WithHeadingRow, WithColumns
{
    public array $seen = [];

    public function array(array $array): void
    {
        $this->seen = $array;
    }

    public function columns(): array
    {
        return [
            Hyperlink::make('Site', 'site'),
            Hyperlink::make('Link', 'link')->url(),
            Hyperlink::make('Tip', 'tip')->tooltip(),
            Hyperlink::make('Both', 'both')->url(),
        ];
    }
}

class HyperlinkImportTest extends TestCase
{
    public function test_read_link_columns_from_php_file(): void
    {
        $importer = new LinkImporter();
        Excel::import($importer, storage_path('app/php_links.xlsx'));
        file_put_contents(storage_path('app/php_links_import.json'), json_encode($importer->seen, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES));
        $this->assertNotEmpty($importer->seen);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }

    protected function getEnvironmentSetUp($app): void
    {
        $app['config']->set('database.default', 'testing');
        $app['config']->set('database.connections.testing', ['driver' => 'sqlite', 'database' => ':memory:']);
    }
}
