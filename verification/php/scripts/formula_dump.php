<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$ws = IOFactory::load($argv[1])->getActiveSheet();
$out = [];
foreach ($ws->getRowIterator() as $row) foreach ($row->getCellIterator() as $cell) {
    $out[$cell->getCoordinate()] = [$cell->getDataType(), (string) $cell->getValue()];
}
ksort($out); echo json_encode($out), "\n";
