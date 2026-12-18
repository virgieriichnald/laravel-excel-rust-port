<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Shared\Date as D;
foreach (['01/02/24', '15-Jan-99', 'Jan 5 24', '2024-01-15', '1/2/03', '24-01-15 10:00', '5 Jan 99', '31/12/69', '01/02/70'] as $c) {
    echo json_encode($c), " => ", var_export(D::stringToExcel($c), true), "\n";
}
