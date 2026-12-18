<?php
// Writes XLS hyperlinks with PhpSpreadsheet, and reads back the links of the file given (or its own).
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;

function links_of(string $path): array {
    $out = [];
    foreach (IOFactory::load($path)->getAllSheets() as $ws) {
        foreach ($ws->getCoordinates() as $coord) {
            $c = $ws->getCell($coord);
            if ($c->hasHyperlink()) {
                $out[] = [$ws->getTitle(), $coord, $c->getHyperlink()->getUrl()];
            }
        }
    }
    return $out;
}

$book = new Spreadsheet();
$ws = $book->getActiveSheet();
$ws->setTitle('One');
$ws->setCellValue('A1', 'web');
$ws->getCell('A1')->getHyperlink()->setUrl('https://ok.test/x?y=1');
$ws->setCellValue('A2', 'inner');
$ws->getCell('A2')->getHyperlink()->setUrl('internal:One!A1');
$ws->setCellValue('A3', 'mail');
$ws->getCell('A3')->getHyperlink()->setUrl('mailto:a@b.test');
IOFactory::createWriter($book, 'Xls')->save(__DIR__ . '/php_hlink.xls');
echo json_encode(links_of(__DIR__ . '/php_hlink.xls'), JSON_UNESCAPED_SLASHES), "\n";
echo json_encode(links_of($argv[1] ?? __DIR__ . '/php_hlink.xls'), JSON_UNESCAPED_SLASHES), "\n";
