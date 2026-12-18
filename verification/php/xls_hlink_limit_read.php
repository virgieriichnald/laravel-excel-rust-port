<?php
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\IOFactory;
foreach ($argv as $i => $path) { if ($i === 0) continue;
    $c = IOFactory::load($path)->getActiveSheet()->getCell('A1');
    $u = $c->hasHyperlink() ? $c->getHyperlink()->getUrl() : null;
    echo basename($path), ' ', $u === null ? 'null' : strlen($u) . ' ' . substr($u, 0, 30) . ' ... ' . substr($u, -10), "\n";
}
