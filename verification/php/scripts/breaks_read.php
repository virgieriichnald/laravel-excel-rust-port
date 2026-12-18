<?php
// Reads row breaks and print areas per sheet with PhpSpreadsheet, as JSON.
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$book = IOFactory::load($argv[1]);
$out = [];
foreach ($book->getAllSheets() as $ws) {
    $breaks = array_keys($ws->getRowBreaks());
    $out[] = ['title' => $ws->getTitle(), 'rowBreaks' => $breaks, 'printArea' => $ws->getPageSetup()->getPrintArea()];
}
echo json_encode($out, JSON_PRETTY_PRINT), "\n";
