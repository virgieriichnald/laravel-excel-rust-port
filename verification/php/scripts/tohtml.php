<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
use Maatwebsite\Excel\Helpers\RichTextReader;
$ws = IOFactory::load($argv[1])->getActiveSheet();
$out = [];
for ($r = 1; $r <= 31; $r++) {
    $out[] = RichTextReader::toHtml($ws->getCell('A' . $r));
}
echo json_encode($out, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES), "\n";
