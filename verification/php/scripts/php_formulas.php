<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
$ss = new Spreadsheet();
$ws = $ss->getActiveSheet(); $ws->setTitle('Calc');
$rows = [[1, '=SUM(A1:A2)'], [2, '=A1&"<x>"'], ['=Calc!A1+B2', '="A1"&B2'], ['=IF(A1>0,"yes","no")', '=FLOOR.XCL(A1,2)'], ['=A0+A1', '=LOG10(A1)']];
foreach ($rows as $r => $cells) foreach ($cells as $c => $v) $ws->getCell(chr(65 + $c) . ($r + 1))->setValue($v);
IOFactory::createWriter($ss, 'Ods')->save(__DIR__ . '/php_formulas.ods');
