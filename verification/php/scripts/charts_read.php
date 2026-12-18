<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$reader = IOFactory::createReader('Xlsx');
$reader->setIncludeCharts(true);
$ss = $reader->load($argv[1]);
$out = [];
foreach ($ss->getAllSheets() as $ws) {
    foreach ($ws->getChartCollection() as $c) {
        $plot = $c->getPlotArea();
        $groups = [];
        foreach ($plot->getPlotGroup() as $g) {
            $series = [];
            foreach ($g->getPlotOrder() as $i) {
                $label = $g->getPlotLabelByIndex($i);
                $cat = $g->getPlotCategoryByIndex($i);
                $val = $g->getPlotValuesByIndex($i);
                $series[] = [
                    'label' => $label ? [$label->getDataSource(), $label->getDataValues()] : null,
                    'cat' => $cat ? [$cat->getDataSource(), $cat->getDataValues()] : null,
                    'val' => [$val->getDataSource(), $val->getDataValues()],
                ];
            }
            $groups[] = ['type' => $g->getPlotType(), 'dir' => $g->getPlotDirection(), 'grouping' => $g->getPlotGrouping(), 'series' => $series];
        }
        $leg = $c->getLegend();
        $out[] = [
            'name' => $c->getName(),
            'sheet' => $ws->getTitle(),
            'from' => $c->getTopLeftPosition()['cell'] ?? $c->getTopLeftCell(),
            'to' => $c->getBottomRightCell(),
            'title' => $c->getTitle() ? $c->getTitle()->getCaptionText() : null,
            'xTitle' => $c->getXAxisLabel() ? $c->getXAxisLabel()->getCaptionText() : null,
            'yTitle' => $c->getYAxisLabel() ? $c->getYAxisLabel()->getCaptionText() : null,
            'legend' => $leg ? $leg->getPosition() : null,
            'groups' => $groups,
        ];
    }
}
echo json_encode($out, JSON_PRETTY_PRINT), "\n";
