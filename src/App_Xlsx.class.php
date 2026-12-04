<?php
/**
 * A minimal .xlsx writer for PHP.
 *
 * Writes one sheet of flat cells, with no dependency and no PHP extension.
 * An .xlsx is a zip of XML parts, and the zip container here is built by hand
 * with store-only entries, so this works whether or not ZipArchive is compiled
 * in. Everything it uses - crc32(), pack(), str_pad() - is core PHP.
 *
 * It exists because CSV loses data the moment Excel opens it. A telephone
 * number written as 07700 900123 comes back as 7700900123. A reporting month
 * written as 2026-12 comes back as a date. Neither is recoverable, and no
 * amount of quoting in the CSV prevents it, because the damage is done by
 * Excel's import rules rather than by the file.
 *
 * Deliberately small. No styles, no formulas, no merged cells, no dates as
 * serial numbers, no multiple sheets. That is enough for a data export, and
 * every feature left out is a feature that cannot corrupt a file someone else
 * has to open.
 *
 * Cell types follow the PHP type of the value:
 *
 *   - int or float  -> a numeric cell, so figures sum in Excel
 *   - anything else -> an inline string, left exactly as given
 *
 * So '07700 900123' stays '07700 900123' and '2026-12' stays '2026-12', while
 * 123.45 is still a number.
 *
 * Usage:
 *
 *   $x = new App_Xlsx('Report');
 *   $x->add_row(['Reference', 'Telephone', 'Amount']);
 *   $x->add_row(['ABC123', '07700 900123', 1234.56]);
 *   $x->download('report.xlsx');   // or ->save('/path/report.xlsx')
 *
 * @license MIT
 */
class App_Xlsx {

	private $rows = [];
	private $sheet_name = 'Sheet1';

	public function __construct($sheet_name = 'Sheet1') {
		// Excel rejects these characters in a sheet name, and silently truncates at 31.
		$sheet_name = str_replace(['\\', '/', '?', '*', '[', ']', ':'], ' ', (string)$sheet_name);
		$this->sheet_name = substr(trim($sheet_name), 0, 31);
		if ($this->sheet_name === '') {
			$this->sheet_name = 'Sheet1';
		}
	}

	public function add_row(array $cells) {
		$this->rows[] = $cells;
	}

	public function add_rows(array $rows) {
		foreach ($rows as $row) {
			$this->add_row((array)$row);
		}
	}

	public function row_count() {
		return count($this->rows);
	}

	/**
	 * Column index (0 based) to an Excel column name: 0 = A, 26 = AA, 108 = DE.
	 */
	public static function column_name($index) {
		$name = '';
		$index = (int)$index;
		while ($index >= 0) {
			$name = chr(65 + ($index % 26)) . $name;
			$index = (int)($index / 26) - 1;
		}
		return $name;
	}

	/**
	 * Strip the characters XML 1.0 cannot carry. A stray control character out of
	 * a free-text field is enough to make Excel declare the whole file corrupt,
	 * and a data export is not the place to discover that.
	 */
	private static function clean($text) {
		$text = (string)$text;
		$text = preg_replace('/[\x00-\x08\x0B\x0C\x0E-\x1F]/u', '', $text);
		if ($text === null) {
			// preg_replace returns null on invalid UTF-8; fall back to a safe pass.
			$text = preg_replace('/[\x00-\x08\x0B\x0C\x0E-\x1F]/', '', (string)$text);
		}
		return htmlspecialchars($text, ENT_QUOTES | ENT_XML1, 'UTF-8');
	}

	private function sheet_xml() {
		$xml  = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n";
		$xml .= '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';
		$xml .= '<sheetData>';

		$r = 0;
		foreach ($this->rows as $row) {
			$r++;
			$xml .= '<row r="' . $r . '">';
			$c = 0;
			foreach ($row as $value) {
				$ref = self::column_name($c) . $r;
				$c++;
				if ($value === null || $value === '') {
					continue; // an empty cell is better left out than written blank
				}
				if (is_int($value) || is_float($value)) {
					$xml .= '<c r="' . $ref . '"><v>' . rtrim(rtrim(sprintf('%.10F', $value), '0'), '.') . '</v></c>';
				} else {
					$xml .= '<c r="' . $ref . '" t="inlineStr"><is><t xml:space="preserve">' . self::clean($value) . '</t></is></c>';
				}
			}
			$xml .= '</row>';
		}

		$xml .= '</sheetData></worksheet>';
		return $xml;
	}

	private function parts() {
		$content_types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
			. '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
			. '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
			. '<Default Extension="xml" ContentType="application/xml"/>'
			. '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
			. '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
			. '</Types>';

		$root_rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
			. '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
			. '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
			. '</Relationships>';

		$workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
			. '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
			. ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
			. '<sheets><sheet name="' . self::clean($this->sheet_name) . '" sheetId="1" r:id="rId1"/></sheets>'
			. '</workbook>';

		$workbook_rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' . "\n"
			. '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
			. '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
			. '</Relationships>';

		return [
			'[Content_Types].xml'     => $content_types,
			'_rels/.rels'             => $root_rels,
			'xl/workbook.xml'         => $workbook,
			'xl/_rels/workbook.xml.rels' => $workbook_rels,
			'xl/worksheets/sheet1.xml'   => $this->sheet_xml(),
		];
	}

	/**
	 * The zip container, store-only (no compression), built by hand so that no
	 * extension is required. Store-only costs file size and nothing else: Excel
	 * reads it exactly the same.
	 */
	public function build() {

		$parts  = $this->parts();
		$local  = '';
		$central = '';
		$offset = 0;
		$count  = 0;

		// A fixed timestamp keeps the output byte-identical for identical data,
		// which makes two runs of the same month diffable.
		$dos_time = 0;
		$dos_date = (2026 - 1980) << 9 | 1 << 5 | 1;

		foreach ($parts as $name => $content) {

			$crc = crc32($content);
			$len = strlen($content);

			$header = pack('V', 0x04034b50)   // local file header signature
				. pack('v', 20)               // version needed
				. pack('v', 0)                // flags
				. pack('v', 0)                // method: 0 = stored
				. pack('v', $dos_time)
				. pack('v', $dos_date)
				. pack('V', $crc)
				. pack('V', $len)             // compressed size
				. pack('V', $len)             // uncompressed size
				. pack('v', strlen($name))
				. pack('v', 0)                // extra field length
				. $name;

			$local .= $header . $content;

			$central .= pack('V', 0x02014b50) // central directory signature
				. pack('v', 20)               // version made by
				. pack('v', 20)               // version needed
				. pack('v', 0)
				. pack('v', 0)
				. pack('v', $dos_time)
				. pack('v', $dos_date)
				. pack('V', $crc)
				. pack('V', $len)
				. pack('V', $len)
				. pack('v', strlen($name))
				. pack('v', 0)                // extra
				. pack('v', 0)                // comment
				. pack('v', 0)                // disk number
				. pack('v', 0)                // internal attributes
				. pack('V', 32)               // external attributes
				. pack('V', $offset)
				. $name;

			$offset += strlen($header) + $len;
			$count++;
		}

		$end = pack('V', 0x06054b50)
			. pack('v', 0)
			. pack('v', 0)
			. pack('v', $count)
			. pack('v', $count)
			. pack('V', strlen($central))
			. pack('V', $offset)
			. pack('v', 0);

		return $local . $central . $end;
	}

	/**
	 * Send the file to the browser as a download.
	 */
	public function download($filename) {
		$data = $this->build();
		header('Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
		header('Content-Disposition: attachment; filename="' . str_replace('"', '', $filename) . '"');
		header('Content-Length: ' . strlen($data));
		header('Cache-Control: max-age=0');
		echo $data;
	}

	public function save($path) {
		return file_put_contents($path, $this->build());
	}

}
