<?php
// Pictures in XLS: PhpSpreadsheet writes two sheets (PNG, a 200x200 PNG over 8 KB, JPEG, one-side sizes and an
// explicit column width), then both the PHP file and the Rust file are read back and their drawings compared.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\IOFactory;
use PhpOffice\PhpSpreadsheet\Worksheet\Drawing;

$dir = __DIR__;
$png = $dir . '/vendor/orchestra/testbench-core/laravel/storage/app/drawing_probe.png';
$big = $dir . '/pictures_big.png';
$jpg = $dir . '/pictures_probe.jpg';
if (!file_exists($big)) {
    $im = imagecreatetruecolor(200, 200);
    for ($y = 0; $y < 200; $y++) for ($x = 0; $x < 200; $x++) {
        imagesetpixel($im, $x, $y, imagecolorallocate($im, ($x * 37 + $y * 11) % 256, ($x * $y) % 256, ($x + $y * 7) % 256));
    }
    imagepng($im, $big);
    $jm = imagecreatetruecolor(80, 60);
    for ($y = 0; $y < 60; $y++) for ($x = 0; $x < 80; $x++) {
        imagesetpixel($jm, $x, $y, imagecolorallocate($jm, $x * 3, $y * 4, 128));
    }
    imagejpeg($jm, $jpg, 90);
}

$book = new Spreadsheet();
$one = $book->getActiveSheet();
$one->setTitle('Pics');
$one->setCellValue('A1', 'x');
$one->getColumnDimension('B')->setWidth(20);
$d = new Drawing(); $d->setPath($png); $d->setCoordinates('B2'); $d->setWidth(40); $d->setHeight(40); $d->setWorksheet($one);
$d = new Drawing(); $d->setPath($png); $d->setCoordinates('D5'); $d->setWidth(64); $d->setHeight(64); $d->setWorksheet($one);
$d = new Drawing(); $d->setPath($png); $d->setCoordinates('F1'); $d->setOffsetX(3); $d->setOffsetY(4); $d->setWidth(24); $d->setHeight(24); $d->setWorksheet($one);

$two = $book->createSheet();
$two->setTitle('Second');
$d = new Drawing(); $d->setPath($jpg); $d->setCoordinates('A3'); $d->setOffsetX(5); $d->setOffsetY(7); $d->setWidth(120); $d->setWorksheet($two);
$d = new Drawing(); $d->setPath($big); $d->setCoordinates('C2'); $d->setResizeProportional(false); $d->setWidth(100); $d->setHeight(50); $d->setWorksheet($two);

IOFactory::createWriter($book, 'Xls')->save($dir . '/php_pictures.xls');

function describe_drawings(string $path): array {
    $book = IOFactory::load($path);
    $out = [];
    foreach ($book->getAllSheets() as $ws) {
        $list = [];
        foreach ($ws->getDrawingCollection() as $dr) {
            $list[] = [$dr->getCoordinates(), $dr->getOffsetX(), $dr->getOffsetY(), $dr->getWidth(), $dr->getHeight()];
        }
        $out[$ws->getTitle()] = $list;
    }
    return $out;
}
$php = describe_drawings($dir . '/php_pictures.xls');
echo 'php ', json_encode($php), "\n";
if (file_exists($dir . '/rs_pictures.xls')) {
    $rs = describe_drawings($dir . '/rs_pictures.xls');
    echo 'rs  ', json_encode($rs), "\n";
    echo $php == $rs ? "SAME\n" : "DIFF\n";
}
echo 'sizes php=', filesize($dir . '/php_pictures.xls'), ' big=', filesize($big), ' jpg=', filesize($jpg), "\n";
