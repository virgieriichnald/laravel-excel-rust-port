<?php
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Shared\Date;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Style\NumberFormat;
use PhpOffice\PhpSpreadsheet\Writer\Xls;
use PhpOffice\PhpSpreadsheet\IOFactory;

Date::setExcelCalendar(Date::CALENDAR_MAC_1904);
$book = new Spreadsheet();
$ws = $book->getActiveSheet();
$ws->setCellValue('A1', 'when');
$ws->setCellValue('B1', 'serial');
$ws->setCellValue('A2', Date::dateTimeToExcel(new DateTime('2020-01-01 00:00:00')));
$ws->getStyle('A2')->getNumberFormat()->setFormatCode(NumberFormat::FORMAT_DATE_YYYYMMDD);
$ws->setCellValue('B2', 1.5);
$ws->setCellValue('A3', Date::dateTimeToExcel(new DateTime('2021-03-04 06:00:00')));
$ws->getStyle('A3')->getNumberFormat()->setFormatCode(NumberFormat::FORMAT_DATE_DATETIME);
$ws->setCellValue('B3', 7);
IOFactory::createWriter($book, 'Xls')->save(__DIR__ . '/php_1904.xls');
echo "written\n";
