<?php
// Comments in XLS: does PhpSpreadsheet's Xls writer keep a cell comment? Written, then read back.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
$book = new Spreadsheet();
$ws = $book->getActiveSheet();
$ws->setCellValue('A1', 'noted');
$ws->getComment('A1')->getText()->createTextRun('a note');
$ws->getComment('A1')->setAuthor('someone');
IOFactory::createWriter($book, 'Xls')->save(__DIR__ . '/php_comment.xls');
$back = IOFactory::load(__DIR__ . '/php_comment.xls')->getActiveSheet();
echo 'comments in the file: ', count($back->getComments()), "\n";
echo 'file size: ', filesize(__DIR__ . '/php_comment.xls'), "\n";
