<?php
namespace Tests;

use Maatwebsite\Excel\Concerns\FromArray;
use Maatwebsite\Excel\Concerns\WithCharts;
use Maatwebsite\Excel\Concerns\WithTitle;
use Maatwebsite\Excel\Excel as E;
use Maatwebsite\Excel\Facades\Excel;
use Orchestra\Testbench\TestCase;
use PhpOffice\PhpSpreadsheet\Chart\Chart;
use PhpOffice\PhpSpreadsheet\Chart\DataSeries;
use PhpOffice\PhpSpreadsheet\Chart\DataSeriesValues;
use PhpOffice\PhpSpreadsheet\Chart\Legend;
use PhpOffice\PhpSpreadsheet\Chart\PlotArea;
use PhpOffice\PhpSpreadsheet\Chart\Title;

class ChartKindsExport implements FromArray, WithCharts, WithTitle
{
    public function title(): string { return 'Sales'; }

    public function array(): array
    {
        return [['X', 'Y', 'Z'], [1, 2, 5], [2, 4, 3], [3, 3, 4]];
    }

    public function charts(): array
    {
        $scatter = new DataSeries(
            DataSeries::TYPE_SCATTERCHART,
            null,
            range(0, 0),
            [new DataSeriesValues('String', null, null, 1, ['Y'])],
            [new DataSeriesValues('Number', "'Sales'!\$A\$2:\$A\$4", null, 3)],
            [new DataSeriesValues('Number', "'Sales'!\$B\$2:\$B\$4", null, 3)]
        );
        $a = new Chart('scatter', new Title('Points'), new Legend(Legend::POSITION_BOTTOM, null, false), new PlotArea(null, [$scatter]));
        $a->setTopLeftPosition('E1');
        $a->setBottomRightPosition('K16');

        $radar = new DataSeries(
            DataSeries::TYPE_RADARCHART,
            DataSeries::GROUPING_STANDARD,
            range(0, 0),
            [new DataSeriesValues('String', null, null, 1, ['Z'])],
            [new DataSeriesValues('String', "'Sales'!\$A\$2:\$A\$4", null, 3)],
            [new DataSeriesValues('Number', "'Sales'!\$C\$2:\$C\$4", null, 3)]
        );
        $b = new Chart('radar', new Title('Shape'), null, new PlotArea(null, [$radar]));
        $b->setTopLeftPosition('E18');
        $b->setBottomRightPosition('K33');

        return [$a, $b];
    }
}

class ChartKindsTest extends TestCase
{
    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }

    public function test_write_scatter_and_radar(): void
    {
        $bytes = Excel::raw(new ChartKindsExport(), E::XLSX);
        file_put_contents(__DIR__ . '/../php_chart_kinds.xlsx', $bytes);
        $this->assertGreaterThan(0, strlen($bytes));
    }
}
