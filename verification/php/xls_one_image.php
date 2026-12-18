<?php
// One picture in XLS: the records PhpSpreadsheet writes for it, for comparison with the Rust writer.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Worksheet\Drawing;
$book = new Spreadsheet();
$ws = $book->getActiveSheet();
$ws->setTitle('Pics');
$ws->setCellValue('A1', 'x');
$d = new Drawing();
$d->setPath(__DIR__ . '/vendor/orchestra/testbench-core/laravel/storage/app/drawing_probe.png');
$d->setCoordinates('B2');
$d->setOffsetX(0);
$d->setOffsetY(0);
$d->setWidth(40);
$d->setHeight(40);
$ws->getCell('B2')->getHyperlink();
$d->setWorksheet($ws);
IOFactory::createWriter($book, 'Xls')->save(__DIR__ . '/php_one_image.xls');
echo filesize(__DIR__ . '/php_one_image.xls'), "\n";
