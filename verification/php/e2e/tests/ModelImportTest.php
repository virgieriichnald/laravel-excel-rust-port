<?php
namespace Tests;

use Illuminate\Database\Eloquent\Model;
use Illuminate\Support\Facades\Schema;
use Maatwebsite\Excel\Concerns\ToModel;
use Maatwebsite\Excel\Concerns\WithBatchInserts;
use Maatwebsite\Excel\Concerns\WithEvents;
use Maatwebsite\Excel\Concerns\WithValidation;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use Maatwebsite\Excel\Events\AfterBatch;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

class ModelItem extends Model
{
    protected $table = 'items';
    public $timestamps = false;
    protected $guarded = [];
}

// Scenario from env: MODEL_BATCH (rows per batch), MODEL_SKIP_ZERO (model() returns null for qty 0),
// MODEL_MULTI (each row gives two models). Each scenario runs in its own process.
class ModelImportProbe implements ToModel, WithHeadingRow, WithBatchInserts, WithEvents, WithValidation
{
    public function rules(): array
    {
        return getenv('MODEL_VALIDATE') === '1' ? ['qty' => 'integer'] : [];
    }

    public static array $models = [];
    public static array $events = [];

    public function model(array $row): Model|array|null
    {
        if (getenv('MODEL_SKIP_ZERO') === '1' && (string) ($row['qty'] ?? '') === '0') {
            return null;
        }
        if (getenv('MODEL_BOGUS') === '1' && ($row['name'] ?? '') === 'c') {
            $row['no_such_column'] = 'x';
        }
        $attributes = [$row];
        if (getenv('MODEL_MULTI') === '1') {
            $attributes[] = ['name' => ($row['name'] ?? '') . '2', 'qty' => $row['qty'] ?? null];
        }
        $models = [];
        foreach ($attributes as $a) {
            self::$models[] = $a;
            $models[] = new ModelItem($a);
        }
        return getenv("MODEL_MULTI") === "1" ? $models : $models[0];
    }

    public function batchSize(): int
    {
        return (int) (getenv('MODEL_BATCH') ?: 1);
    }

    public function registerEvents(): array
    {
        return [
            AfterBatch::class => fn ($e) => self::$events[] = ['AfterBatch', $e->getStartRow()],
            \Maatwebsite\Excel\Events\BeforeImport::class => fn ($e) => self::$events[] = ['BeforeImport'],
            \Maatwebsite\Excel\Events\BeforeSheet::class => fn ($e) => self::$events[] = ['BeforeSheet'],
            \Maatwebsite\Excel\Events\AfterSheet::class => fn ($e) => self::$events[] = ['AfterSheet'],
            \Maatwebsite\Excel\Events\AfterImport::class => fn ($e) => self::$events[] = ['AfterImport'],
            \Maatwebsite\Excel\Events\ImportFailed::class => fn ($e) => self::$events[] = ['ImportFailed'],
        ];
    }
}

class ModelImportTest extends TestCase
{
    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }

    protected function getEnvironmentSetUp($app): void
    {
        $app['config']->set('database.default', 'testing');
        $app['config']->set('database.connections.testing', ['driver' => 'sqlite', 'database' => ':memory:']);
    }

    public function test_model_import(): void
    {
        Schema::create('items', function ($t) {
            $t->id();
            $t->string('name')->nullable();
            $t->string('qty')->nullable();
        });
        $file = getenv('MODEL_FILE') ?: __DIR__ . '/../model_input.csv';
        try {
            Excel::import(new ModelImportProbe(), $file);
        } catch (\Throwable $e) {
            file_put_contents(__DIR__ . '/../model_error.txt', get_class($e) . ': ' . $e->getMessage());
        }
        $db = ModelItem::orderBy('id')->get(['name', 'qty'])->map->getAttributes()->values()->all();
        file_put_contents(
            __DIR__ . '/../model_out_' . (getenv('MODEL_NAME') ?: 'run') . '.json',
            json_encode(['models' => ModelImportProbe::$models, 'events' => ModelImportProbe::$events, 'db' => $db],
                JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT)
        );
        $this->assertNotEmpty(ModelImportProbe::$models);
    }
}
