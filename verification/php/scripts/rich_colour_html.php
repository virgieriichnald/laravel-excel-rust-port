<?php
// Reads rich text cells with Laravel's RichTextReader::toHtml, one JSON object per row (rows 1..31).
require __DIR__ . '/vendor/autoload.php';
use Maatwebsite\Excel\Helpers\RichTextReader;
use PhpOffice\PhpSpreadsheet\IOFactory;
$ws = IOFactory::load($argv[1])->getActiveSheet();
$out = [];
for ($r = 1; $r <= 31; $r++) {
    $cell = $ws->getCell('A' . $r);
    $v = $cell->getValue();
    if ($v instanceof \PhpOffice\PhpSpreadsheet\RichText\RichText) {
        $out[$r] = RichTextReader::toHtml($cell);
    }
}
echo json_encode($out, JSON_UNESCAPED_SLASHES | JSON_UNESCAPED_UNICODE), "\n";
