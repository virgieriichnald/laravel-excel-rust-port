<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Pdf\Dompdf;
$ss = new Spreadsheet(); $ws = $ss->getActiveSheet();
$ws->setCellValue('A1', true); $ws->setCellValue('B1', 2.5); $ws->setCellValue('C1', null); $ws->setCellValue('D1', "l1\nl2"); $ws->setCellValue('E1', '=1+2');
$w = new Dompdf($ss);
$m = new ReflectionMethod($w, 'generateHTMLAll'); $m->setAccessible(true);
$h = $m->invoke($w);
preg_match('/<tbody>.*<\/tbody>/s', $h, $mm); echo $mm[0], "\n";
