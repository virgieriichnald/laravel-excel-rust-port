<?php
// XLS hyperlink length limit: PhpSpreadsheet writes URLs of several byte lengths; read each file back.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
$results = [];
foreach ([4000, 4080, 4085, 4086, 4087, 4100] as $len) {
    $url = 'https://ok.test/' . str_repeat('a', $len - strlen('https://ok.test/'));
    $book = new Spreadsheet();
    $ws = $book->getActiveSheet();
    $ws->setCellValue('A1', 'x');
    $ws->getCell('A1')->getHyperlink()->setUrl($url);
    $path = __DIR__ . "/php_hlink_len_$len.xls";
    try {
        IOFactory::createWriter($book, 'Xls')->save($path);
    } catch (\Throwable $e) {
        $results[] = [$len, 'write_error', $e->getMessage()];
        continue;
    }
    $back = IOFactory::load($path)->getActiveSheet()->getCell('A1');
    $got = $back->hasHyperlink() ? $back->getHyperlink()->getUrl() : null;
    $results[] = [$len, 'read', $got === null ? null : strlen($got), $got === $url];
}
echo json_encode($results), "\n";
