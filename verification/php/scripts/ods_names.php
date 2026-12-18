<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
$r = new PhpOffice\PhpSpreadsheet\Reader\Ods();
echo json_encode($r->listWorksheetNames($argv[1])), "\n";
