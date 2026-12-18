<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Reader\Ods\FormulaTranslator;
use PhpOffice\PhpSpreadsheet\Writer\Ods\Formula;
$cases = json_decode(file_get_contents(__DIR__ . '/formula_cases.json'), true);
$f = new Formula([]);
$out = [];
foreach ($cases as [$input, $of]) {
    $ods = $f->convertFormula($input, '');
    $formula = substr($ods, strpos($ods, ':=') + 1);
    $out[] = [$ods, FormulaTranslator::convertToExcelFormulaValue($formula)];
}
echo json_encode($out, JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT), "\n";
