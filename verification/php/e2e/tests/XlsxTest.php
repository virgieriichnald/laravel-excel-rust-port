<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithValidation;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class XlsxSample implements FromArray, WithHeadings
{
    public function array(): array { return [['Ann', 3], ['Bob', 2.5]]; }
    public function headings(): array { return ['Name', 'Qty']; }
}

class XlsxImporter implements ToArray, WithHeadingRow, WithValidation
{
    public array $seen = [];
    public function array(array $array): void { $this->seen = $array; }
    public function rules(): array { return ['qty' => 'required|numeric']; }
}

class XlsxTest extends TestCase
{
    public function test_xlsx_store_import_and_download(): void
    {
        Excel::store(new XlsxSample(), 'xlsx_sample.xlsx', 'local');
        $path = storage_path('app/xlsx_sample.xlsx');
        $this->assertFileExists($path);

        $imp = new XlsxImporter();
        Excel::import($imp, $path);
        fwrite(STDOUT, "XLSX_IMPORT=" . json_encode($imp->seen) . "\n");
        $this->assertSame([['name' => 'Ann', 'qty' => 3], ['name' => 'Bob', 'qty' => 2.5]], $imp->seen);

        $response = Excel::download(new XlsxSample(), 'out.xlsx');
        ob_start();
        $response->sendContent();
        $bytes = ob_get_clean();
        fwrite(STDOUT, "DOWNLOAD_HEAD=" . substr($bytes, 0, 2) . " LEN=" . strlen($bytes) . "\n");
        $this->assertSame('PK', substr($bytes, 0, 2));
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }

    protected function getEnvironmentSetUp($app): void
    {
        $app['config']->set('filesystems.disks.local', ['driver' => 'local', 'root' => storage_path('app')]);
    }
}
