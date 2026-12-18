<?php
// Print areas in XLS: PhpSpreadsheet writes two sheets with print areas, then both files are read back.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
$book = new Spreadsheet();
$first = $book->getActiveSheet();
$first->setTitle('Printed');
$first->setCellValue('A1', 'a'); $first->setCellValue('B1', 'b'); $first->setCellValue('C1', 'c'); $first->setCellValue('A2', 'd');
$first->getPageSetup()->setPrintArea('A1:B2');
$second = $book->createSheet();
$second->setTitle('Second');
$second->setCellValue('A1', 'x');
$second->getPageSetup()->setPrintArea('A2:C4');
IOFactory::createWriter($book, 'Xls')->save(__DIR__ . '/php_print.xls');
function areas(string $path): array {
    $book = IOFactory::load($path);
    $out = [];
    foreach ($book->getAllSheets() as $ws) {
        $out[$ws->getTitle()] = $ws->getPageSetup()->isPrintAreaSet() ? $ws->getPageSetup()->getPrintArea() : null;
    }
    return $out;
}
$php = areas(__DIR__ . '/php_print.xls');
$rs = areas(__DIR__ . '/rs_print.xls');
echo 'php ', json_encode($php), "\n";
echo 'rs  ', json_encode($rs), "\n";
echo $php == $rs ? "SAME\n" : "DIFF\n";
