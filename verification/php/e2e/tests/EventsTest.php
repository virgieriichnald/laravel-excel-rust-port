<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\Export;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use Maatwebsite\Excel\Concerns\WithMultipleSheets;
use Maatwebsite\Excel\Events\AfterImport;
use Maatwebsite\Excel\Events\AfterSheet;
use Maatwebsite\Excel\Events\BeforeExport;
use Maatwebsite\Excel\Events\BeforeImport;
use Maatwebsite\Excel\Events\BeforeSheet;
use Maatwebsite\Excel\Events\BeforeWriting;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

function logEvents(): array
{
    $log = fn (string $n) => function ($e) use ($n) { EventLog::$log[] = $n; };
    return [
        BeforeExport::class => $log('BeforeExport'),
        BeforeWriting::class => $log('BeforeWriting'),
        BeforeSheet::class => $log('BeforeSheet'),
        AfterSheet::class => $log('AfterSheet'),
        BeforeImport::class => $log('BeforeImport'),
        AfterImport::class => $log('AfterImport'),
    ];
}

class EventLog { public static array $log = []; }

class OneSheet implements FromArray, WithEvents
{
    public function array(): array { return [['a', 1], ['b', 2]]; }
    public function registerEvents(): array { return logEvents(); }
}

class Workbook implements WithMultipleSheets, Export, WithEvents
{
    public function sheets(): array { return [new OneSheet(), 'Second' => new OneSheet()]; }
    public function registerEvents(): array { return logEvents(); }
}

class CsvImportOne implements ToArray, WithHeadingRow, WithEvents
{
    public function array(array $array): void {}
    public function registerEvents(): array { return logEvents(); }
}

class ImportWorkbook implements WithMultipleSheets, \Maatwebsite\Excel\Concerns\Import, WithEvents
{
    public function sheets(): array { return [0 => new CsvImportOne(), 1 => new CsvImportOne()]; }
    public function registerEvents(): array { return logEvents(); }
}

class EventsTest extends TestCase
{
    private function record(string $label, callable $run): void
    {
        EventLog::$log = [];
        $run();
        fwrite(STDOUT, "SEQ " . $label . "=" . implode(',', EventLog::$log) . "\n");
    }

    public function test_event_sequences(): void
    {
        $this->record('xlsx_single', fn () => Excel::raw(new OneSheet(), \Maatwebsite\Excel\Excel::XLSX));
        $this->record('xlsx_multi', fn () => Excel::raw(new Workbook(), \Maatwebsite\Excel\Excel::XLSX));
        $this->record('csv_multi', fn () => Excel::raw(new Workbook(), \Maatwebsite\Excel\Excel::CSV));

        $file = storage_path('app/events_import.csv');
        @mkdir(dirname($file), 0777, true);
        file_put_contents($file, "Name,Qty\nAnn,3\n");
        $this->record('import_single', fn () => Excel::import(new CsvImportOne(), $file, null, \Maatwebsite\Excel\Excel::CSV));

        $xlsx = storage_path('app/events_multi.xlsx');
        file_put_contents($xlsx, Excel::raw(new Workbook(), \Maatwebsite\Excel\Excel::XLSX));
        $this->record('import_multi_xlsx', fn () => Excel::import(new ImportWorkbook(), $xlsx));
        $this->assertTrue(true);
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
