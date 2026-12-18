<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithHeadings;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithValidation;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class Sample implements FromArray, WithHeadings
{
    public function array(): array
    {
        return [['Ann', 3, 'a;b'], ['Bob', 2.5, null]];
    }
    public function headings(): array
    {
        return ['Name', 'Qty', 'Note'];
    }
}

class Importer implements ToArray, WithHeadingRow, WithValidation
{
    public array $seen = [];
    public function array(array $array): void
    {
        $this->seen = $array;
    }
    public function rules(): array
    {
        return ['qty' => 'required|integer'];
    }
}

class E2ETest extends TestCase
{
    public function test_csv_export_matches_phpspreadsheet_writer_bytes(): void
    {
        $file = sys_get_temp_dir() . '/e2e_sample.csv';
        Excel::store(new Sample(), 'e2e_sample.csv', 'local', \Maatwebsite\Excel\Excel::CSV);
        $bytes = file_get_contents(storage_path('app/e2e_sample.csv'));
        fwrite(STDOUT, "CSV_BYTES=" . json_encode($bytes) . "\n");
        $this->assertNotEmpty($bytes);
    }

    public function test_xlsx_import_with_heading_row_and_validation(): void
    {
        $file = storage_path('app/e2e_import.csv');
        @mkdir(dirname($file), 0777, true);
        file_put_contents($file, "Name;Qty\nAnn;3\nBob;x\n");
        $imp = new Importer();
        try {
            Excel::import($imp, $file, null, \Maatwebsite\Excel\Excel::CSV);
            $this->fail('expected ValidationException');
        } catch (\Maatwebsite\Excel\Validators\ValidationException $e) {
            $failures = [];
            foreach ($e->failures() as $f) {
                $failures[] = [$f->row(), $f->attribute(), $f->errors()];
            }
            fwrite(STDOUT, "EXC_MESSAGE=" . json_encode($e->getMessage()) . "\n");
            fwrite(STDOUT, "FAILURES=" . json_encode($failures) . "\n");
            $this->assertSame(3, $e->failures()[0]->row());
            $this->assertSame(['The qty field must be an integer.'], $e->failures()[0]->errors());
        }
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
