<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$ws = IOFactory::load($argv[1])->getActiveSheet();
$out = [];
foreach ($ws->getDrawingCollection() as $d) {
    $out[] = [$d->getCoordinates(), $d->getOffsetX(), $d->getOffsetY(), $d->getWidth(), $d->getHeight()];
}
echo json_encode($out), "\n";
