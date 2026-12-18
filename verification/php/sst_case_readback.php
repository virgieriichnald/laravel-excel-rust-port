<?php
// Readback of a Rust-written rich text file: the colour case of each cell, and RichTextReader::toHtml.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$book = IOFactory::load(__DIR__ . '/rs_sst_case.xlsx');
$ws = $book->getActiveSheet();
foreach (['A1', 'A2', 'A3'] as $c) {
    $cell = $ws->getCell($c)->getValue();
    $runs = $cell instanceof \PhpOffice\PhpSpreadsheet\RichText\RichText ? $cell->getRichTextElements() : [];
    $colours = array_map(fn($r) => $r->getFont() ? $r->getFont()->getColor()->getRGB() : null, $runs);
    echo $c, ' colours=', json_encode($colours), "\n";
}
