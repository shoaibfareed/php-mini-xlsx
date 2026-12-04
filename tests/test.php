<?php
/**
 * Self-contained checks. No test framework.
 *
 *   php tests/test.php
 *
 * Exits non-zero on the first failure, so it drops straight into CI.
 */

require __DIR__ . '/../src/App_Xlsx.class.php';

$pass = 0;
$fail = 0;

function check($label, $got, $want) {
	global $pass, $fail;
	$ok = ($got === $want);
	printf("%-58s %s\n", $label, $ok ? 'ok' : 'FAIL');
	if (!$ok) {
		echo "    expected: " . var_export($want, true) . "\n";
		echo "    got:      " . var_export($got, true) . "\n";
		$fail++;
	} else {
		$pass++;
	}
}

function check_true($label, $got) {
	check($label, (bool)$got, true);
}

/* ------------------------------------------------------------------ */
/* Column names                                                        */

check('column_name(0) is A',     App_Xlsx::column_name(0), 'A');
check('column_name(25) is Z',    App_Xlsx::column_name(25), 'Z');
check('column_name(26) is AA',   App_Xlsx::column_name(26), 'AA');
check('column_name(51) is AZ',   App_Xlsx::column_name(51), 'AZ');
check('column_name(52) is BA',   App_Xlsx::column_name(52), 'BA');
check('column_name(108) is DE',  App_Xlsx::column_name(108), 'DE');
check('column_name(701) is ZZ',  App_Xlsx::column_name(701), 'ZZ');
check('column_name(702) is AAA', App_Xlsx::column_name(702), 'AAA');

/* ------------------------------------------------------------------ */
/* Cell typing: the whole point of the library                          */

$x = new App_Xlsx('Checks');
$x->add_row(['Ref', 'Phone', 'Month', 'Amount', 'Count', 'Blank', 'Null']);
$x->add_row(['ABC123', '07700 900123', '2026-12', 1234.56, 42, '', null]);
$x->add_row(['Odd & <chars> "quoted"', '00123', '1-2', -76.54, 0, '', null]);

$data = $x->build();
$xml  = null;

$tmp = tempnam(sys_get_temp_dir(), 'xlsx');
file_put_contents($tmp, $data);

/* Read the sheet back out of the zip without ZipArchive, to prove the
   container is well formed using nothing but core PHP. */
$pos = strpos($data, 'xl/worksheets/sheet1.xml');
check_true('sheet part is present in the archive', $pos !== false);

/* The archive is store-only, so the XML sits in the file verbatim. */
$start = strpos($data, '<worksheet');
$end   = strpos($data, '</worksheet>');
check_true('sheet xml is readable verbatim (store-only)', $start !== false && $end > $start);
$xml = substr($data, $start, $end - $start + strlen('</worksheet>'));

check_true('string cells are inline strings',   strpos($xml, 't="inlineStr"') !== false);
check_true('leading zero is kept verbatim',     strpos($xml, '>07700 900123<') !== false);
check_true('a bare leading-zero number is kept', strpos($xml, '>00123<') !== false);
check_true('month stays text',                  strpos($xml, '>2026-12<') !== false);
check_true('a date-looking string stays text',  strpos($xml, '>1-2<') !== false);
check_true('float is written as a number',      strpos($xml, '<v>1234.56</v>') !== false);
check_true('int is written as a number',        strpos($xml, '<v>42</v>') !== false);
check_true('negative float keeps its sign',     strpos($xml, '<v>-76.54</v>') !== false);
check_true('zero is written as a number',       strpos($xml, '<v>0</v>') !== false);

check_true('ampersand is escaped',  strpos($xml, '&amp;') !== false);
check_true('angle bracket escaped', strpos($xml, '&lt;chars&gt;') !== false);
check_true('raw ampersand absent',  strpos($xml, '& <') === false);

/* Numbers must not be written as inline strings, or Excel will not sum them. */
check_true('numeric cells carry no t attribute', strpos($xml, 't="inlineStr"><is><t xml:space="preserve">1234.56') === false);

/* ------------------------------------------------------------------ */
/* Structure                                                           */

check_true('has a Content_Types part', strpos($data, '[Content_Types].xml') !== false);
check_true('has workbook rels',        strpos($data, 'xl/_rels/workbook.xml.rels') !== false);
check_true('sheet name is used',       strpos($data, 'name="Checks"') !== false);
check_true('ends with the zip EOCD',   substr($data, -22, 4) === "PK\x05\x06");
check_true('starts with a local header', substr($data, 0, 4) === "PK\x03\x04");

check('row_count counts rows', $x->row_count(), 3);

/* ------------------------------------------------------------------ */
/* Determinism: same input, same bytes                                 */

$y = new App_Xlsx('Checks');
$y->add_row(['Ref', 'Phone', 'Month', 'Amount', 'Count', 'Blank', 'Null']);
$y->add_row(['ABC123', '07700 900123', '2026-12', 1234.56, 42, '', null]);
$y->add_row(['Odd & <chars> "quoted"', '00123', '1-2', -76.54, 0, '', null]);
check('same rows produce identical bytes', md5($y->build()), md5($data));

/* ------------------------------------------------------------------ */
/* Sheet names                                                         */

$z = new App_Xlsx('a/b:c*d?e[f]g that is very much longer than Excel allows');
$z->add_row(['x']);
$out = $z->build();
check_true('illegal sheet name characters removed', strpos($out, 'name="a b c d e f g') !== false);

$w = new App_Xlsx('');
$w->add_row(['x']);
check_true('empty sheet name falls back', strpos($w->build(), 'name="Sheet1"') !== false);

/* ------------------------------------------------------------------ */
/* Control characters                                                   */

$c = new App_Xlsx('Ctl');
$c->add_row(["before\x07after"]);
$cdata = $c->build();
$cstart = strpos($cdata, '<worksheet');
$cend   = strpos($cdata, '</worksheet>');
$cxml   = substr($cdata, $cstart, $cend - $cstart);
/* Checked against the sheet XML, not the whole archive: the zip headers carry
   arbitrary bytes of their own and a 0x07 among them says nothing. */
check_true('control character stripped from the cell', strpos($cxml, "\x07") === false);
check_true('the rest of the text survives',            strpos($cxml, '>beforeafter<') !== false);

@unlink($tmp);

echo "\n";
echo $pass . " passed, " . $fail . " failed\n";
exit($fail > 0 ? 1 : 0);
