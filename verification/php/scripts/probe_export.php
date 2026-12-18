<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Helper\Html;
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xlsx;
use PhpOffice\PhpSpreadsheet\Cell\DataType;
use PhpOffice\PhpSpreadsheet\RichText\Run;
use PhpOffice\PhpSpreadsheet\IOFactory;
$cases = json_decode(file_get_contents(__DIR__.'/cases.json'), true);
$book = new Spreadsheet(); $ws = $book->getActiveSheet();
$out = [];
foreach ($cases as $i => $html) {
    $rich = (new Html)->toRichTextObject('<div>' . $html . '</div>');
    $ws->getCell('A' . ($i + 1))->setValueExplicit($rich, DataType::TYPE_INLINE);
}
$path = __DIR__.'/php_rich_export.xlsx';
(new Xlsx($book))->save($path);
// Read back runs
$read = IOFactory::load($path)->getActiveSheet();
foreach ($cases as $i => $html) {
    $v = $read->getCell('A' . ($i + 1))->getValue();
    $runs = [];
    if ($v instanceof \PhpOffice\PhpSpreadsheet\RichText\RichText) {
        foreach ($v->getRichTextElements() as $el) {
            $f = $el instanceof Run ? $el->getFont() : null;
            $runs[] = ['t' => $el->getText(),
                'b' => $f ? (bool)$f->getBold() : false,
                'i' => $f ? (bool)$f->getItalic() : false,
                'u' => $f ? $f->getUnderline() : 'none',
                's' => $f ? (bool)$f->getStrikethrough() : false,
                'sup' => $f ? (bool)$f->getSuperscript() : false,
                'sub' => $f ? (bool)$f->getSubscript() : false,
                'c' => $f ? $f->getColor()->getRGB() : null,
                'sz' => $f ? $f->getSize() : null,
                'n' => $f ? $f->getName() : null];
        }
    } else { $runs = ['plain' => (string)$v]; }
    $out[] = ['html' => $html, 'runs' => $runs];
}
echo json_encode($out, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES), "\n";
