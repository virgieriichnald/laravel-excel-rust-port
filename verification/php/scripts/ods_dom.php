<?php
$zip = new ZipArchive(); $zip->open($argv[1]);
$xml = $zip->getFromName('content.xml');
$dom = new DOMDocument(); $ok = $dom->loadXML($xml);
echo "loadXML=", var_export($ok, true), "\n";
$off = 'urn:oasis:names:tc:opendocument:xmlns:office:1.0';
echo "body=", $dom->getElementsByTagNameNS($off, 'body')->length, " spreadsheet=", $dom->getElementsByTagNameNS($off, 'spreadsheet')->length, "\n";
$tbl = 'urn:oasis:names:tc:opendocument:xmlns:table:1.0';
echo "tables=", $dom->getElementsByTagNameNS($tbl, 'table')->length, "\n";
echo "lookup office=", var_export($dom->lookupNamespaceUri('office'), true), "\n";
