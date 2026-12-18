<?php
// Writes an XLS with hyperlinks of several kinds on two sheets, then reads each linked cell back.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xls;
use PhpOffice\PhpSpreadsheet\IOFactory;

$book = new Spreadsheet();
$s1 = $book->getActiveSheet();
$s1->setTitle('One');
$cases = [
    'A1' => ['https://ok.test/a?q=1', 'url'],
    'A2' => ['mailto:x@y.z', 'mail'],
    'A3' => ['sheet://Two!A1', 'internal'],
    'A4' => ['other.xls', 'local'],
    'A5' => ['../up/file.xls', 'updir'],
    'A6' => ['https://ok.test/b', 'range'],
];
foreach ($cases as $coord => [$url, $text]) {
    $s1->setCellValue($coord, $text);
    $s1->getCell($coord)->getHyperlink()->setUrl($url);
}
$s1->setCellValue('B1', 'wide');
$s1->getCell('B1')->getHyperlink()->setUrl('https://ok.test/wide');
$s1->mergeCells('B1:C2');
$s2 = $book->createSheet();
$s2->setTitle('Two');
$s2->setCellValue('A1', 'target');
$s2->setCellValue('C3', 'linked');
$s2->getCell('C3')->getHyperlink()->setUrl('https://ok.test/second');
IOFactory::createWriter($book, 'Xls')->save(__DIR__ . '/php_links.xls');

$read = IOFactory::load(__DIR__ . '/php_links.xls');
$out = [];
foreach ($read->getAllSheets() as $ws) {
    foreach ($ws->getCoordinates() as $coord) {
        $cell = $ws->getCell($coord);
        if ($cell->hasHyperlink()) {
            $out[] = [$ws->getTitle(), $coord, $cell->getHyperlink()->getUrl()];
        }
    }
}
echo json_encode($out, JSON_UNESCAPED_UNICODE), "\n";
