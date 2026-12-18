<?php
// The fallback path of DateValue::setUpArray for each zero-containing triplet: date_parse of "a-b-c" (after
// adjustYear), then of "b-a-c" when the first fails. Fields are false when empty (§59).
require __DIR__ . "/vendor/autoload.php";
use PhpOffice\PhpSpreadsheet\Calculation\DateTimeExcel\Helpers;
$out = [];
foreach (json_decode(file_get_contents(__DIR__ . '/twodigit_table.json'), true) as [$key, $serial]) {
    if (!str_contains($key, '0')) continue;
    $t1 = explode(' ', str_replace('/', ' ', $key));
    foreach ($t1 as &$t) { if (is_numeric($t) && $t > 31) { if ($t < 100) $t += 1900; } }
    unset($t);
    $s = implode(' ', $t1);
    $tv1 = $t1[0]; $tv2 = $t1[1]; $tv3 = $t1[2];
    Helpers::adjustYear((string) $tv1, (string) $tv2, $tv3);
    $p1 = date_parse($tv1 . '-' . $tv2 . '-' . $tv3);
    $p2 = date_parse($tv2 . '-' . $tv1 . '-' . $tv3);
    $out[] = [$key, $tv1, $tv2, $tv3, $p1['year'], $p1['month'], $p1['day'], $p1['error_count'], $p2['year'], $p2['month'], $p2['day'], $p2['error_count'], $serial];
}
file_put_contents(__DIR__ . '/dp_zero3.json', json_encode($out));
