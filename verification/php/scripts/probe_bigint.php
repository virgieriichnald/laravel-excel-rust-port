<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\IOFactory;
$vals = [9007199254740993, 9007199254740992, 12345678901234567];
$ss = new Spreadsheet(); $ws = $ss->getActiveSheet();
foreach ($vals as $i => $v) { $ws->setCellValue('A' . ($i + 1), $v); }
(new Xlsx($ss))->save('php_bigint.xlsx');
$r = IOFactory::load('php_bigint.xlsx')->getActiveSheet();
foreach ($vals as $i => $v) { $c = $r->getCell('A' . ($i + 1)); echo "in=$v read=", var_export($c->getValue(), true), " str=", $c->getValueString(), "\n"; }
