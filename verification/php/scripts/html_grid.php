<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
// Reads an HTML file with PhpSpreadsheet's HTML reader (what Laravel-Excel imports) and prints sheet 0 as a grid.
$book = IOFactory::createReader('Html')->load($argv[1]);
$ws = $book->getSheet(0);
$grid = [];
foreach ($ws->toArray(null, true, true, false) as $row) {
    $grid[] = array_map(function ($v) { if ($v === null) return null; if (is_bool($v)) return $v ? 'BOOL:TRUE' : 'BOOL:FALSE'; return (string) $v; }, $row);
}
echo json_encode($grid, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES), "\n";
