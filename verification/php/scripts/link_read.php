<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$ws = IOFactory::load($argv[1])->getActiveSheet();
$out = [];
foreach ($ws->getHyperlinkCollection() as $coord => $h) {
    $out[$coord] = ['url' => $h->getUrl(), 'tooltip' => $h->getTooltip()];
}
ksort($out);
$vals = [];
for ($r = 1; $r <= 8; $r++) { $vals['A' . $r] = (string) $ws->getCell('A' . $r)->getValue(); }
echo json_encode(['links' => $out, 'values' => $vals], JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES), "\n";
