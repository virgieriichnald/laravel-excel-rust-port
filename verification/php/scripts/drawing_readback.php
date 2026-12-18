<?php
// Reads every drawing of the first sheet back with PhpSpreadsheet and prints its geometry.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Worksheet\Drawing;
foreach (array_slice($argv, 1) as $f) {
    $ws = IOFactory::load($f)->getActiveSheet();
    $out = [];
    foreach ($ws->getDrawingCollection() as $d) {
        $out[] = [$d->getCoordinates(), $d->getOffsetX(), $d->getOffsetY(), $d->getWidth(), $d->getHeight()];
    }
    echo basename($f), ' => ', json_encode($out), "\n";
}
