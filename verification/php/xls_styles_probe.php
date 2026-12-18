<?php
// Styles in XLS: PhpSpreadsheet writes the same styled sheet itself, and both files are read back per cell.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Style\Border;
use PhpOffice\PhpSpreadsheet\Style\Fill;

$book = new Spreadsheet();
$ws = $book->getActiveSheet();
$ws->setTitle('Styled');
$ws->setCellValue('A1', 'bold red');
$ws->setCellValue('B1', 1.5);
$ws->setCellValue('A2', 1234.5);
$ws->setCellValue('B2', 'text');
$ws->setCellValue('A3', 'x');
$ws->getStyle('A1')->getFont()->setBold(true)->getColor()->setRGB('FF0000');
$ws->getStyle('A2')->getNumberFormat()->setFormatCode('#,##0.00');
$ws->getStyle('A2')->getFill()->setFillType(Fill::FILL_SOLID)->getStartColor()->setRGB('00FF00');
$ws->getStyle('A2')->getAlignment()->setHorizontal('center')->setWrapText(true);
$ws->getStyle('A2')->getFont()->setSize(14)->setItalic(true);
$ws->getStyle('A3')->getBorders()->getAllBorders()->setBorderStyle(Border::BORDER_THIN);
$ws->getStyle('A3')->getBorders()->getAllBorders()->getColor()->setRGB('0000FF');
$ws->getStyle('C1')->getFill()->setFillType(Fill::FILL_SOLID)->getStartColor()->setRGB('FFFF00');
$ws->getStyle('C2')->getBorders()->getLeft()->setBorderStyle(Border::BORDER_THIN);
$ws->getStyle('B1:B3')->getNumberFormat()->setFormatCode('0.00');
IOFactory::createWriter($book, 'Xls')->save(__DIR__ . '/php_styles.xls');

function dump_cells(string $path): array {
    $ws = IOFactory::load($path)->getActiveSheet();
    $out = [];
    foreach (['A1', 'A2', 'A3', 'B1', 'B2', 'B3', 'C1', 'C2'] as $c) {
        $cell = $ws->getCell($c);
        $st = $ws->getStyle($c);
        $b = $st->getBorders()->getLeft();
        $out[$c] = [
            'value' => $cell->getValue(),
            'bold' => $st->getFont()->getBold(),
            'italic' => $st->getFont()->getItalic(),
            'size' => $st->getFont()->getSize(),
            'font' => $st->getFont()->getColor()->getRGB(),
            'fill' => $st->getFill()->getFillType(),
            'fillc' => $st->getFill()->getStartColor()->getRGB(),
            'fmt' => $st->getNumberFormat()->getFormatCode(),
            'halign' => $st->getAlignment()->getHorizontal(),
            'wrap' => $st->getAlignment()->getWrapText(),
            'lborder' => $b->getBorderStyle(),
            'lcolour' => $b->getColor()->getRGB(),
        ];
    }
    return $out;
}
$php = dump_cells(__DIR__ . '/php_styles.xls');
$rs = dump_cells(__DIR__ . '/rs_styles.xls');
foreach ($php as $c => $p) {
    $r = $rs[$c];
    $diff = array_keys(array_filter($p, fn($v, $k) => $r[$k] !== $v, ARRAY_FILTER_USE_BOTH));
    echo $c, ' ', $diff === [] ? 'SAME' : 'DIFF ' . implode(',', $diff), "\n";
    if ($diff !== []) { echo '  php: ', json_encode($p), "\n  rs:  ", json_encode($r), "\n"; }
}
