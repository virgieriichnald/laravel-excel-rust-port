<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithChunkReading;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Events\AfterChunk;
use Maatwebsite\Excel\Events\AfterImport;
use Maatwebsite\Excel\Events\AfterSheet;
use Maatwebsite\Excel\Events\BeforeImport;
use Maatwebsite\Excel\Events\BeforeSheet;
use Maatwebsite\Excel\Events\ImportFailed;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;

class EventProbeImport implements ToArray, WithEvents, WithChunkReading
{
    public static array $log = [];

    public function __construct(private int $chunk = 0) {}

    public function array(array $rows): void
    {
        self::$log[] = ['rows', count($rows)];
    }

    public function chunkSize(): int
    {
        return $this->chunk > 0 ? $this->chunk : 1000;
    }

    public function registerEvents(): array
    {
        $note = fn (string $name) => fn ($e) => self::$log[] = [$name, method_exists($e, 'getStartRow') ? $e->getStartRow() : null];
        return [
            BeforeImport::class => $note('BeforeImport'),
            BeforeSheet::class => $note('BeforeSheet'),
            AfterChunk::class => $note('AfterChunk'),
            AfterSheet::class => $note('AfterSheet'),
            AfterImport::class => $note('AfterImport'),
            ImportFailed::class => function ($e) {
                self::$log[] = ['ImportFailed', get_class($e->getException())];
            },
        ];
    }
}

class HeadingChunkImport extends EventProbeImport implements \Maatwebsite\Excel\Concerns\WithHeadingRow
{
}

class PlainEventImport extends EventProbeImport
{
    public function __construct()
    {
        parent::__construct(0);
    }
}

class PlainNoChunk implements ToArray, WithEvents
{
    public function array(array $rows): void
    {
        EventProbeImport::$log[] = ['rows', count($rows)];
    }

    public function registerEvents(): array
    {
        return (new EventProbeImport(0))->registerEvents();
    }
}

class EventsProbeTest extends TestCase
{
    private function input(): string
    {
        $ss = new Spreadsheet();
        $ws = $ss->getActiveSheet();
        $ws->fromArray([['Name', 'Qty'], ['a', 1], ['b', 2], ['c', 3], ['d', 4], ['e', 5]], null, 'A1');
        $path = storage_path('app/events_input.xlsx');
        (new Xlsx($ss))->save($path);
        return $path;
    }

    public function test_scenario(): void
    {
        $scenario = getenv('EVENTS_SCENARIO') ?: 'good:2';
        [$kind, $chunk] = explode(':', $scenario);
        $chunk = (int) $chunk;
        $path = str_contains($kind, 'bad') ? $this->bad() : $this->input();
        EventProbeImport::$log = [];
        try {
            $kind === 'heading' ? Excel::import(new HeadingChunkImport(2), $path) : (str_starts_with($kind, 'plain') ? Excel::import(new PlainNoChunk(), $path) : Excel::import(new EventProbeImport($chunk), $path));
        } catch (\Throwable $e) {
            EventProbeImport::$log[] = ['thrown', get_class($e), implode(' | ', array_map(fn ($f) => ($f['class'] ?? '') . '::' . ($f['function'] ?? ''), array_slice($e->getTrace(), 0, 6)))];
        }
        file_put_contents(storage_path('app/events_' . $kind . $chunk . '.json'), json_encode(EventProbeImport::$log));
        $this->assertTrue(true);
    }

    private function bad(): string
    {
        $bad = storage_path('app/events_bad.xlsx');
        file_put_contents($bad, 'not a spreadsheet');
        return $bad;
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
