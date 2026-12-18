<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$book = IOFactory::load($argv[1]);
$out = [];
foreach ($book->getAllSheets() as $ws) {
    $p = $ws->getProtection();
    $breaks = [];
    foreach ($ws->getRowBreaks() as $coord => $b) { $breaks[$coord] = $b->getBreakType(); }
    ksort($breaks);
    $out[$ws->getTitle()] = [
        'protected' => $p->isProtectionEnabled(),
        'sheet' => $p->getSheet(),
        'password_hash' => $p->getPassword(),
        'flags' => [
            'formatCells' => $p->getFormatCells(), 'formatColumns' => $p->getFormatColumns(), 'formatRows' => $p->getFormatRows(),
            'insertColumns' => $p->getInsertColumns(), 'insertRows' => $p->getInsertRows(), 'insertHyperlinks' => $p->getInsertHyperlinks(),
            'deleteColumns' => $p->getDeleteColumns(), 'deleteRows' => $p->getDeleteRows(), 'selectLockedCells' => $p->getSelectLockedCells(),
            'sort' => $p->getSort(), 'autoFilter' => $p->getAutoFilter(), 'pivotTables' => $p->getPivotTables(),
            'selectUnlockedCells' => $p->getSelectUnlockedCells(), 'objects' => $p->getObjects(), 'scenarios' => $p->getScenarios(),
        ],
        'row_breaks' => $breaks,
        'print_area' => $ws->getPageSetup()->getPrintArea(),
    ];
}
echo json_encode($out, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES), "\n";
