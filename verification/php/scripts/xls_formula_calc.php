<?php
// Recalculates every formula of the Rust-written file with PhpSpreadsheet's calculation engine.
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';

use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Calculation\Calculation;

$lines = array_values(array_filter(array_map('rtrim', file(__DIR__ . '/formulas.txt', FILE_IGNORE_NEW_LINES))));
$book = IOFactory::load(__DIR__ . '/rs_formulas.xls');
$ws = $book->getSheet(0);
$calc = Calculation::getInstance($book);
foreach ($lines as $i => $line) {
    $cell = $ws->getCell('A' . ($i + 1));
    $value = $calc->calculateCellValue($cell);
    echo str_pad($line, 28), ' => ', is_bool($value) ? ($value ? 'TRUE' : 'FALSE') : var_export($value, true), "\n";
}
