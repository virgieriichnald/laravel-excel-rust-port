<?php
namespace Tests;

use Maatwebsite\Excel\Columns\Hyperlink;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class LinkExport implements FromArray, WithColumns
{
    public function array(): array
    {
        return [
            ['site' => 'https://x.test/a', 'link' => 'Alpha', 'tip' => 'https://beta.test', 'both' => 'Gamma'],
            ['site' => '', 'link' => 'Delta', 'tip' => '', 'both' => ''],
            ['site' => 'https://plain.test/p', 'link' => 'Eps', 'tip' => 'https://zeta.test', 'both' => 'Eta'],
            ['site' => 'https://n.test/7', 'link' => null, 'tip' => 'https://zero.test', 'both' => 'Theta'],
        ];
    }

    public function columns(): array
    {
        return [
            Hyperlink::make('Site', 'site'),
            Hyperlink::make('Link', 'link')->url('https://example.com/static'),
            Hyperlink::make('Tip', 'tip')->tooltip('Open it'),
            Hyperlink::make('Both', 'both')->url('https://a.test')->tooltip('T'),
        ];
    }
}

class HyperlinkTest extends TestCase
{
    public function test_write_hyperlink_file(): void
    {
        $path = storage_path('app/php_links.xlsx');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new LinkExport(), \Maatwebsite\Excel\Excel::XLSX));
        $this->assertFileExists($path);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
