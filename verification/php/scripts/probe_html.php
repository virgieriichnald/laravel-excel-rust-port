<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Html;
use PhpOffice\PhpSpreadsheet\Style\Font;
$ss = new Spreadsheet(); $ws = $ss->getActiveSheet();
$ws->setTitle('Sheet <one>');
$ws->fromArray([['Name', 'Qty'], ['Ann & "Co"', 3], [null, 0.5], ['', true]], null, 'A1');
$ws->getStyle('A1')->getFont()->setBold(true);
$ws->setCellValue('C1', "line1\nline2");
$ws->setCellValue('D1', '=1+2');
$ws->getCell('D1')->setValueExplicit('=1+2', \PhpOffice\PhpSpreadsheet\Cell\DataType::TYPE_FORMULA);
$w = new Html($ss);
echo $w->generateHTMLAll(), "\n";
