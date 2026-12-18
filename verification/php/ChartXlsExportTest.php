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

class ChartProbeExportXls implements FromArray, WithCharts, WithTitle
{
    public function title(): string
    {
        return 'Sales';
    }

    public function array(): array
    {
        return [['Month', 'Sales', 'Cost'], ['Jan', 10, 4], ['Feb', 20, 8], ['Mar', 15, 6]];
    }

    public function charts(): array
    {
        $cats = [new DataSeriesValues('String', "'Sales'!\$A\$2:\$A\$4", null, 3)];
        $columns = new DataSeries(
            DataSeries::TYPE_BARCHART,
            DataSeries::GROUPING_CLUSTERED,
            range(0, 1),
            [new DataSeriesValues('String', null, null, 1, ['Sales']), new DataSeriesValues('String', null, null, 1, ['Cost'])],
            [$cats[0], $cats[0]],
            [
                new DataSeriesValues('Number', "'Sales'!\$B\$2:\$B\$4", null, 3),
                new DataSeriesValues('Number', "'Sales'!\$C\$2:\$C\$4", null, 3),
            ],
            DataSeries::DIRECTION_COL
        );
        $column = new Chart(
            'columns',
            new Title('Monthly'),
            new Legend(Legend::POSITION_BOTTOM, null, false),
            new PlotArea(null, [$columns]),
            true,
            DataSeries::DEFAULT_EMPTY_AS,
            new Title('Month'),
            new Title('Amount')
        );
        $column->setTopLeftPosition('E1');
        $column->setBottomRightPosition('K16');

        $pie = new DataSeries(
            DataSeries::TYPE_PIECHART,
            null,
            range(0, 0),
            [],
            [new DataSeriesValues('String', "'Sales'!\$A\$2:\$A\$4", null, 3)],
            [new DataSeriesValues('Number', "'Sales'!\$B\$2:\$B\$4", null, 3)]
        );
        $share = new Chart(
            'share',
            new Title('Share'),
            new Legend(Legend::POSITION_RIGHT, null, false),
            new PlotArea(null, [$pie])
        );
        $share->setTopLeftPosition('E18');
        $share->setBottomRightPosition('K33');

        return [$column, $share];
    }
}

class ChartXlsExportTest extends TestCase
{
    public function test_write_charts_as_xls(): void
    {
        $path = storage_path('app/php_charts.xls');
        file_put_contents($path, Excel::raw(new ChartProbeExportXls(), E::XLS));
        $this->assertFileExists($path);
        $reader = \PhpOffice\PhpSpreadsheet\IOFactory::createReaderForFile($path);
        $reader->setIncludeCharts(true);
        $book = $reader->load($path);
        fwrite(STDERR, 'CHARTS_READ ' . count($book->getActiveSheet()->getChartCollection()) . PHP_EOL);
    }

    protected function getPackageProviders($app): array
    {
        return [\Maatwebsite\Excel\ExcelServiceProvider::class];
    }
}
