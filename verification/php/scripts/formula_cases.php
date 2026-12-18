<?php
require 'D:/Laravel-Excel-4.x/vendor/autoload.php';
use PhpOffice\PhpSpreadsheet\Writer\Ods\Formula;
$cases = [
  "=1+2", "=SUM(A1:A2)", "=A1&\"<x>\"", "=Sheet2!A1+B2", "='My Sheet'!\$B\$3",
  "=CEILING.MATH(A1)", "=ceiling (A1)", "=FLOOR.XCL(A1,2)", "=FLOOR.ODS(A1)", "=CEILING.PRECISE(A1)",
  "=\"A1\"&B2", "=\"a\"\"b\"&C3", "=A1:B2", "=\$A\$1", "=XFD1048576", "=A1x", "=ABCD1",
  "=LOG10(A1)", "=A1.5", "='it''s'!A1+1", "=\"unterminated&A1", "=Sheet1!A1:Sheet1!B2",
  "=AB1*Sheet 2!C3", "=A1,B2", "=SUM(A1,B2;C3)", "=IF(A1>0,\"yes\",\"no\")", "=\$A1+A\$1", "=A1+1",
  "=Data!A1&Data!B2", "='a''b'!C4", "=A1:A", "=abc", "=INDIRECT(\"A1\")", "=A1 A2", "=A0+A1048577",
  "=Sheet1!\$A\$1:\$B\$2", "=Ä1+B2", "=A1+é2", "=1+\"\"", "=\"\"\"\"&A1",
];
$f = new Formula([]);
$out = [];
foreach ($cases as $c) { $out[] = [$c, $f->convertFormula($c, '')]; }
echo json_encode($out, JSON_UNESCAPED_UNICODE | JSON_PRETTY_PRINT), "\n";
