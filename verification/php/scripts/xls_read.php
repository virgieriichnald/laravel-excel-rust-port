<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$ss = IOFactory::load($argv[1]);
$out = [];
foreach ($ss->getAllSheets() as $ws) {
    $cells = [];
    foreach ($ws->getCellCollection()->getCoordinates() as $coord) {
        $cell = $ws->getCell($coord);
        $v = $cell->getValue();
        $cells[$coord] = [$cell->getDataType(), is_float($v) ? round($v, 6) : $v];
    }
    ksort($cells);
    $out[] = ['title' => $ws->getTitle(), 'widthA' => $ws->getColumnDimension('A')->getWidth(), 'cells' => $cells];
}
echo json_encode($out, JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT), "\n";
