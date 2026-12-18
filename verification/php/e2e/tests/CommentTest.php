<?php
namespace Tests;

use Maatwebsite\Excel\Columns\Number;
use Maatwebsite\Excel\Columns\Text;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class CommentExport implements FromArray, WithColumns
{
    public function array(): array
    {
        return [
            ['name' => 'Ann', 'qty' => 3],
            ['name' => null, 'qty' => null],
            ['name' => '', 'qty' => 0],
            ['name' => 'Bob', 'qty' => '7'],
        ];
    }

    public function columns(): array
    {
        return [
            Text::make('Name', 'name')->comment('Full name', 'Writer'),
            Number::make('Qty', 'qty')->comment('Quantity'),
        ];
    }
}

class CommentTest extends TestCase
{
    public function test_write_comment_file(): void
    {
        $path = storage_path('app/php_comments.xlsx');
        @mkdir(dirname($path), 0777, true);
        file_put_contents($path, Excel::raw(new CommentExport(), \Maatwebsite\Excel\Excel::XLSX));
        $this->assertFileExists($path);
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
