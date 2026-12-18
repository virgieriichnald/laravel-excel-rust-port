<?php
namespace Tests;

use Maatwebsite\Excel\Columns\RichText;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class RichExport implements FromArray, WithColumns
{
    public function array(): array
    {
        $cases = json_decode(file_get_contents(dirname(__DIR__, 2) . '/rich/cases.json'), true);
        return array_merge(array_map(fn ($c) => ['rich' => $c], $cases), [['rich' => null]]);
    }

    public function columns(): array
    {
        return [RichText::make('Rich', 'rich')];
    }
}

class RichImporter implements ToArray, WithColumns
{
    public array $seen = [];

    public function array(array $array): void
    {
        $this->seen = $array;
    }

    public function columns(): array
    {
        return [RichText::make('Rich', 'rich')];
    }
}

class RichTextTest extends TestCase
{
    public function test_write_rich_file(): void
    {
        $path = storage_path('app/php_rich_laravel.xlsx');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new RichExport(), \Maatwebsite\Excel\Excel::XLSX));
        $this->assertFileExists($path);
    }

    public function test_read_rich_files(): void
    {
        $base = dirname(__DIR__, 2);
        foreach (['php_rich_laravel.xlsx' => 'php_rich_import.json', 'rust_rich_export.xlsx' => 'php_rich_import_of_rust.json'] as $in => $out) {
            $importer = new RichImporter();
            $file = $in === 'php_rich_laravel.xlsx' ? storage_path('app/' . $in) : $base . '/rich/' . $in;
            Excel::import($importer, $file);
            file_put_contents(storage_path('app/' . $out), json_encode($importer->seen, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES));
            $this->assertNotEmpty($importer->seen);
        }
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
