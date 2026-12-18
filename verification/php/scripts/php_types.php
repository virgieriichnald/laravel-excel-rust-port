<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
$ss = new Spreadsheet(); $ws = $ss->getActiveSheet(); $ws->setTitle('Types');
$ws->setCellValue('A1', true);
$ws->setCellValue('B1', 2.5);
$ws->setCellValue('C1', 1);
$ws->setCellValue('D1', 45000); $ws->getStyle('D1')->getNumberFormat()->setFormatCode('yyyy-mm-dd');
$ws->setCellValue('E1', 0.25); $ws->getStyle('E1')->getNumberFormat()->setFormatCode('0%');
$ws->setCellValue('F1', 0.5); $ws->getStyle('F1')->getNumberFormat()->setFormatCode('hh:mm');
$ws->setCellValue('G1', "a  b");
$ws->setCellValue('H1', "l1\nl2");
$ws->setCellValue('I1', ' padded ');
$ws->setCellValue('J1', '=C1*2');
$ws->setCellValue('K1', '007');
$ws->setCellValue('L1', 'x');
IOFactory::createWriter($ss, 'Ods')->save(__DIR__ . '/php_types.ods');
