<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\RichText\Run;
$ws = IOFactory::load($argv[1])->getActiveSheet();
$out = [];
for ($r = 1; $r <= 31; $r++) {
    $v = $ws->getCell('A' . $r)->getValue();
    $runs = [];
    if ($v instanceof \PhpOffice\PhpSpreadsheet\RichText\RichText) {
        foreach ($v->getRichTextElements() as $el) {
            $f = $el instanceof Run ? $el->getFont() : null;
            $runs[] = ['t' => $el->getText(),
                'b' => $f ? (bool)$f->getBold() : false, 'i' => $f ? (bool)$f->getItalic() : false,
                'u' => $f ? $f->getUnderline() !== 'none' : false, 's' => $f ? (bool)$f->getStrikethrough() : false,
                'sup' => $f ? (bool)$f->getSuperscript() : false, 'sub' => $f ? (bool)$f->getSubscript() : false,
                'c' => $f ? strtoupper($f->getColor()->getRGB()) : null,
                'sz' => $f && $f->getSize() != 11 ? (float)$f->getSize() : null,
                'n' => $f && $f->getName() !== 'Calibri' ? $f->getName() : null];
        }
    } elseif ($v !== null && $v !== '') { $runs[] = ['plain' => (string)$v]; }
    $out[] = $runs;
}
echo json_encode($out, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE | JSON_UNESCAPED_SLASHES), "\n";
