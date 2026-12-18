<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Pdf\Dompdf;
$ss = new Spreadsheet(); $ws = $ss->getActiveSheet();
$ws->setCellValue('A1', 'Name'); $ws->setCellValue('B1', 3); $ws->setCellValue('A2', 'Ann');
$w = new Dompdf($ss);
$m = new ReflectionMethod($w, 'generateHTMLAll'); $m->setAccessible(true);
echo $m->invoke($w), "\n";
