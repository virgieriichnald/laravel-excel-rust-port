<?php
// Builds rich text the way Laravel's RichText column does (Html reader), writes XLSX, shows the colours XML.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Helper\Html;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\IOFactory;

$cases = [
    '<font color="#FF0000">hex upper</font>',
    '<font color="#ff00aa">hex lower</font>',
    '<font color="red">named</font>',
    '<font color="rgb(0, 128, 255)">rgb</font>',
];
$book = new Spreadsheet();
$ws = $book->getActiveSheet();
foreach ($cases as $i => $html) {
    $rich = (new Html())->toRichTextObject('<div>' . $html . '</div>');
    $ws->getCell('A' . ($i + 1))->setValue($rich);
}
$path = __DIR__ . '/php_rich_colour.xlsx';
(new Xlsx($book))->save($path);
$back = IOFactory::load($path)->getActiveSheet();
foreach (range(1, count($cases)) as $r) {
    $v = $back->getCell('A' . $r)->getValue();
    $out = [];
    foreach ($v->getRichTextElements() as $e) {
        $out[] = $e->getText() . ' => ' . ($e->getFont() ? $e->getFont()->getColor()->getRGB() : '-');
    }
    echo implode(' | ', $out), "\n";
}
