<?php

require __DIR__ . '/vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Spreadsheet;

$inputs = ['1234567890123456', '9007199254740993'];
$dir = __DIR__;

$xlsxPath = $dir . '/bigint_probe.xlsx';
$xlsPath = $dir . '/bigint_probe.xls';

$ss = new Spreadsheet();
$ws = $ss->getActiveSheet();
foreach ($inputs as $i => $v) {
    $ws->setCellValueExplicit('A' . ($i + 1), $v, DataType::TYPE_NUMERIC);
}
IOFactory::createWriter($ss, 'Xlsx')->save($xlsxPath);

$ss = new Spreadsheet();
$ws = $ss->getActiveSheet();
foreach ($inputs as $i => $v) {
    $ws->setCellValueExplicit('A' . ($i + 1), $v, DataType::TYPE_NUMERIC);
}
IOFactory::createWriter($ss, 'Xls')->save($xlsPath);

echo 'xlsx size=' . filesize($xlsxPath) . ' xls size=' . filesize($xlsPath) . PHP_EOL;

foreach (['xlsx' => $xlsxPath, 'xls' => $xlsPath] as $fmt => $path) {
    $book = IOFactory::load($path);
    $sheet = $book->getActiveSheet();
    foreach (range(1, count($inputs)) as $r) {
        $cell = $sheet->getCell('A' . $r);
        $val = $cell->getValue();
        $calc = $cell->getCalculatedValue();
        printf(
            "%s A%d getValue: type=%s val=%s | getCalculatedValue: type=%s val=%s | dataType=%s\n",
            $fmt,
            $r,
            gettype($val),
            var_export($val, true),
            gettype($calc),
            var_export($calc, true),
            $cell->getDataType()
        );
    }
}
