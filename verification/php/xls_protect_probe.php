<?php
// Sheet protection and horizontal page breaks in XLS: PhpSpreadsheet writes its own file, then both are read back.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
$book = new Spreadsheet();
$ws = $book->getActiveSheet();
$ws->setTitle('Guarded');
$ws->setCellValue('A1', 'a');
$ws->setCellValue('A2', 'b');
$ws->getProtection()->setSheet(true);
$ws->getProtection()->setPassword('secret');
$ws->setBreak('A5', \PhpOffice\PhpSpreadsheet\Worksheet\Worksheet::BREAK_ROW);
$ws->setBreak('A10', \PhpOffice\PhpSpreadsheet\Worksheet\Worksheet::BREAK_ROW);
IOFactory::createWriter($book, 'Xls')->save(__DIR__ . '/php_protect.xls');
function facts(string $path): array {
    $ws = IOFactory::load($path)->getActiveSheet();
    $breaks = array_keys($ws->getRowBreaks());
    sort($breaks);
    return [
        'protected' => $ws->getProtection()->getSheet(),
        'password' => $ws->getProtection()->getPassword(),
        'breaks' => $breaks,
    ];
}
$php = facts(__DIR__ . '/php_protect.xls');
$rs = facts(__DIR__ . '/rs_protect.xls');
echo 'php ', json_encode($php), "\n";
echo 'rs  ', json_encode($rs), "\n";
echo $php == $rs ? "SAME\n" : "DIFF\n";
