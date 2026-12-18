<?php
// Writes the formulas with PhpSpreadsheet (php_formulas.xls) and reads both that file and the Rust-written
// rs_formulas.xls back, printing each formula cell's value and type as JSON.
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Spreadsheet;

$dir = __DIR__;
$lines = array_values(array_filter(array_map('rtrim', file($dir . '/formulas.txt', FILE_IGNORE_NEW_LINES))));

$book = new Spreadsheet();
$sheet = $book->getActiveSheet();
$sheet->setTitle('F');
foreach ($lines as $i => $line) {
    $sheet->setCellValue('A' . ($i + 1), $line);
}
IOFactory::createWriter($book, 'Xls')->save($dir . '/php_formulas.xls');

$out = [];
foreach (['php_formulas.xls', 'rs_formulas.xls'] as $file) {
    $read = IOFactory::load($dir . '/' . $file);
    $ws = $read->getSheet(0);
    $rows = [];
    foreach ($lines as $i => $line) {
        $cell = $ws->getCell('A' . ($i + 1));
        $rows[] = [$line, $cell->getDataType(), $cell->getValue()];
    }
    $out[$file] = $rows;
}
echo json_encode($out, JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT), "\n";
