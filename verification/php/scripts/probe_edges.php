<?php
require 'e2e/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\IOFactory;
function attempt(string $label, callable $f): void {
    try { $f(); echo "$label: ok\n"; } catch (\Throwable $e) { echo "$label: THROWS ", $e->getMessage(), "\n"; }
}
$ss = new Spreadsheet(); $ws = $ss->getActiveSheet();
attempt('reversed B4:A1', fn() => $ws->getPageSetup()->setPrintArea('B4:A1'));
echo 'stored: ', $ws->getPageSetup()->getPrintArea(), "\n";
attempt('absolute $A$1:$B$2', fn() => $ws->getPageSetup()->setPrintArea('$A$1:$B$2'));
attempt('space " A1:B2"', fn() => $ws->getPageSetup()->setPrintArea(' A1:B2'));
attempt('break 0', fn() => $ws->setBreak('A0', \PhpOffice\PhpSpreadsheet\Worksheet\Worksheet::BREAK_ROW));
attempt('break 1048576', fn() => $ws->setBreak('A1048576', \PhpOffice\PhpSpreadsheet\Worksheet\Worksheet::BREAK_ROW));
attempt('break 2000000', fn() => $ws->setBreak('A2000000', \PhpOffice\PhpSpreadsheet\Worksheet\Worksheet::BREAK_ROW));
$ws->getProtection()->setSheet(true); $ws->getProtection()->setPassword('');
$ws->setCellValue('A1', 'x');
(new Xlsx($ss))->save('php_edge.xlsx');
