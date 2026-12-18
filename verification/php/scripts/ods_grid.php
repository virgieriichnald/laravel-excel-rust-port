<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
// Reads an ODS file with PhpSpreadsheet's ODS reader; prints every sheet's grid by title.
$book = IOFactory::createReader('Ods')->load($argv[1]);
$out = [];
foreach ($book->getAllSheets() as $ws) {
    $rows = [];
    foreach ($ws->toArray(null, true, true, false) as $row) {
        $rows[] = array_map(function ($v) { if ($v === null) return null; if (is_bool($v)) return $v ? 'BOOL:TRUE' : 'BOOL:FALSE'; if (is_float($v) || is_int($v)) return 'NUM:' . $v; return 'STR:' . $v; }, $row);
    }
    $out[$ws->getTitle()] = $rows;
}
echo json_encode($out, JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES), "\n";
