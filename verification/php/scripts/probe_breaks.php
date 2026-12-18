<?php
require 'e2e/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
foreach ([[0], [1048576], [5, 1048576]] as $i => $rows) {
    $ss = new Spreadsheet(); $ws = $ss->getActiveSheet(); $ws->setCellValue('A1', 'x');
    try {
        foreach ($rows as $r) { $ws->setBreak('A' . $r, Worksheet::BREAK_ROW); }
        (new Xlsx($ss))->save("php_brk$i.xlsx");
        echo "case $i (" . implode(',', $rows) . "): saved\n";
    } catch (\Throwable $e) { echo "case $i (" . implode(',', $rows) . "): THROWS ", $e->getMessage(), "\n"; }
}
$ss = new Spreadsheet(); $ws = $ss->getActiveSheet(); $ws->setCellValue('A1', 'x');
$ws->getProtection()->setSheet(true); $ws->getProtection()->setPassword('');
$ws->getPageSetup()->setPrintArea('B4:A1');
(new Xlsx($ss))->save('php_edge2.xlsx');
echo "empty password + reversed print area saved\n";
