<?php
namespace Tests;

use Illuminate\Contracts\Queue\ShouldQueue;
use Illuminate\Support\Facades\Schema;
use Illuminate\Support\Facades\Bus;
use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithChunkReading;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Facades\Excel;
use Maatwebsite\Excel\Events\ImportFinished;
use Orchestra\Testbench\TestCase;

class QueuedImport implements ToArray, WithHeadingRow, WithChunkReading, ShouldQueue
{
    public static array $chunks = [];
    public function array(array $array): void { self::$chunks[] = $array; }
    public function chunkSize(): int { return 1; }
}

class QueueTest extends TestCase
{
    protected function setUp(): void
    {
        parent::setUp();
        Schema::create('job_batches', function ($t) {
            $t->string('id', 255)->primary();
            $t->string('name', 255);
            $t->integer('total_jobs');
            $t->integer('pending_jobs');
            $t->integer('failed_jobs');
            $t->longText('failed_job_ids');
            $t->mediumText('options')->nullable();
            $t->integer('cancelled_at')->nullable();
            $t->integer('created_at');
            $t->integer('finished_at')->nullable();
        });
    }

    public function test_queue_import_runs_chunks_through_a_batch(): void
    {
        $file = storage_path('app/queue_import.csv');
        @mkdir(dirname($file), 0777, true);
        file_put_contents($file, "Name,Qty\nAnn,3\nBob,4\nCy,5\n");

        Bus::fake(false); // run jobs for real
        $pending = Excel::queueImport(new QueuedImport(), $file, null, \Maatwebsite\Excel\Excel::CSV);
        fwrite(STDOUT, "PENDING=" . get_class($pending) . "\n");
        unset($pending); // PendingDispatch sends the job when it is destroyed

        $chunks = QueuedImport::$chunks;
        fwrite(STDOUT, "CHUNKS=" . json_encode($chunks) . "\n");
        $this->assertCount(3, $chunks);
        $this->assertSame(['name' => 'Ann', 'qty' => 3], $chunks[0][0]);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }

    protected function getEnvironmentSetUp($app): void
    {
        $app['config']->set('queue.default', 'sync');
        $app['config']->set('filesystems.disks.local', ['driver' => 'local', 'root' => storage_path('app')]);
        $app['config']->set('queue.batching.database', 'testing');
        $app['config']->set('queue.batching.table', 'job_batches');
    }
}
