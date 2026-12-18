<?php
// Differential table: PhpSpreadsheet stringToExcel for numeric triplets A/B/C (1-2 digits) and the date_parse steps.
require __DIR__ . '/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Shared\Date;
$vals = ['0','1','2','5','12','13','24','31','32','69','70','99'];
$rows = [];
foreach ($vals as $a) foreach ($vals as $b) foreach ($vals as $c) {
    $s = "$a/$b/$c";
    $x = Date::stringToExcel($s);
    $rows[] = [$s, $x === false ? null : $x];
}
file_put_contents(__DIR__ . '/twodigit_table.json', json_encode($rows));
echo count($rows), "\n";
