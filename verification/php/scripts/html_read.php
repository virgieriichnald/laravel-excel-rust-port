<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$book = IOFactory::createReader('Html')->load($argv[1]);
$out = [];
foreach ($book->getAllSheets() as $ws) {
    $rows = [];
    foreach ($ws->toArray(null, true, true, false) as $row) { $rows[] = array_map(fn($v) => $v === null ? null : (string) $v, $row); }
    $out[$ws->getTitle()] = $rows;
}
echo json_encode($out, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES), "\n";
