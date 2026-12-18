<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
$ss = new Spreadsheet();
$main = $ss->getActiveSheet(); $main->setTitle('Main');
$main->setCellValue('A1', '=B1*2'); $main->setCellValue('A2', '=B2*2'); $main->setCellValue('A3', '=B3*2');
$main->setCellValue('B1', 5); $main->setCellValue('B2', 6); $main->setCellValue('B3', 7);
$main->setCellValue('C1', '="a"&"b"'); $main->setCellValue('D1', '=Other!A1+1'); $main->setCellValue('E1', '=SUM(B1:B3)');
$other = $ss->createSheet(); $other->setTitle('Other'); $other->setCellValue('A1', 10);
IOFactory::createWriter($ss, 'Xlsx')->save(__DIR__ . '/php_formulas_src.xlsx');
