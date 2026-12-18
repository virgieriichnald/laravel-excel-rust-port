<?php
// Writes the same integers with PhpSpreadsheet (xlsx and xls) and prints type and value of each cell read back.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\Writer\Xls;
use PhpOffice\PhpSpreadsheet\IOFactory;
$vals = [9007199254740993, 9007199254740992, -9007199254740993, 1234567890123456789, 999999999999999];
$book = new Spreadsheet();
$ws = $book->getActiveSheet();
foreach ($vals as $i => $v) { $ws->setCellValue('A' . ($i + 1), $v); }
(new Xlsx($book))->save(__DIR__ . '/php_bigint2.xlsx');
(new Xls($book))->save(__DIR__ . '/php_bigint2.xls');
foreach (['php_bigint2.xlsx', 'php_bigint2.xls', 'rs_bigint.xlsx', 'rs_bigint.xls'] as $f) {
    $sheet = IOFactory::load(__DIR__ . '/' . $f)->getActiveSheet();
    $out = [];
    for ($r = 1; $r <= 5; $r++) {
        $c = $sheet->getCell('A' . $r);
        $out[] = $c->getDataType() . ':' . var_export($c->getValue(), true);
    }
    echo $f, ' => ', implode(' | ', $out), "\n";
}
