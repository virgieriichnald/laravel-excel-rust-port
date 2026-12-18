<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
$path = $argv[1];
$ws = IOFactory::load($path)->getActiveSheet();
$out = [];
foreach ($ws->getComments() as $coord => $c) {
    $out[$coord] = ['text' => $c->getText()->getPlainText(), 'author' => $c->getAuthor(), 'visible' => $c->getVisible()];
}
ksort($out);
echo json_encode($out, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE), "\n";
