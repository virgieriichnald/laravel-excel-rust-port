<?php
namespace Tests;

use Maatwebsite\Excel\Columns\EmptyCell;
use Maatwebsite\Excel\Columns\Enum;
use Maatwebsite\Excel\Columns\Text;
use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\ToArray;
use Maatwebsite\Excel\Concerns\WithColumns;
use Maatwebsite\Excel\Concerns\WithHeadingRow;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;

enum Status: int { case Active = 1; case Gone = 0; }
enum Mode { case Fast; case Slow; }

class EnumExport implements FromArray, WithColumns
{
    public function array(): array
    {
        return [
            ['status' => Status::Active, 'mode' => Mode::Fast, 'plain' => 'x', 'blank' => 'ignored'],
            ['status' => Status::Gone, 'mode' => Mode::Slow, 'plain' => 'y', 'blank' => 'ignored'],
        ];
    }
    public function columns(): array
    {
        return [
            Enum::make('Status', 'status')->of(Status::class),
            Enum::make('Mode', 'mode')->of(Mode::class)->byName(),
            Enum::make('Plain', 'plain'),
            EmptyCell::make('Blank'),
        ];
    }
}

class EnumImport implements ToArray, WithHeadingRow, WithColumns
{
    public static array $seen = [];
    public static int $calls = 0;
    public function array(array $array): void { self::$calls++; self::$seen = $array; }
    public function columns(): array
    {
        return [
            Enum::make('Status', 'status')->of(Status::class),
            Enum::make('Mode', 'mode')->of(Mode::class)->byName(),
        ];
    }
}

class EnumTest extends TestCase
{
    public function test_enum_export_and_import_outputs(): void
    {
        $csv = Excel::raw(new EnumExport(), \Maatwebsite\Excel\Excel::CSV);
        fwrite(STDOUT, "ENUM_CSV=" . json_encode($csv) . "\n");

        $file = storage_path('app/enum_import.csv');
        @mkdir(dirname($file), 0777, true);
        file_put_contents($file, "Status,Mode\n1,Fast\n0,Slow\n9,Nope\n");
        Excel::import(new EnumImport(), $file, null, \Maatwebsite\Excel\Excel::CSV);
        $show = array_map(fn ($row) => array_map(fn ($v) => $v instanceof \UnitEnum ? ($v instanceof \BackedEnum ? 'enum:' . $v->name . '=' . $v->value : 'enum:' . $v->name) : $v, $row), EnumImport::$seen);
        fwrite(STDOUT, "ENUM_IMPORT calls=" . EnumImport::$calls . " seen=" . json_encode($show) . "\n");
        $this->assertTrue(true);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
