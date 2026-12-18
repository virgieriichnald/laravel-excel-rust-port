<?php
require 'e2e/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\Worksheet\Worksheet;
$ss = new Spreadsheet(); $ws = $ss->getActiveSheet(); $ws->setCellValue('A1', 'x');
$ws->setBreak('A2000000', Worksheet::BREAK_ROW);
try { (new Xlsx($ss))->save('php_brk2m.xlsx'); echo "2000000: saved\n"; } catch (\Throwable $e) { echo "2000000: THROWS ", $e->getMessage(), "\n"; }
