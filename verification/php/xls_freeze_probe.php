<?php
// Freeze panes in XLS: PhpSpreadsheet writes B3, A2 and A1 itself, and reads the Rust files back.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
foreach (['B3', 'A2', 'A1'] as $cell) {
    $book = new Spreadsheet();
    $ws = $book->getActiveSheet();
    $ws->setCellValue('A1', 'a'); $ws->setCellValue('A2', 'b'); $ws->setCellValue('A3', 'c');
    $ws->freezePane($cell);
    IOFactory::createWriter($book, 'Xls')->save(__DIR__ . "/php_freeze_$cell.xls");
}
foreach (['B3', 'A2', 'A1'] as $cell) {
    $f = fn($p) => IOFactory::load($p)->getActiveSheet()->getFreezePane();
    echo "$cell php=", var_export($f(__DIR__ . "/php_freeze_$cell.xls"), true),
         " rust=", var_export(file_exists(__DIR__ . "/rs_freeze_$cell.xls") ? $f(__DIR__ . "/rs_freeze_$cell.xls") : 'missing', true), "\n";
}
