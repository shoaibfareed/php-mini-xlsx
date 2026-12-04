# php-mini-xlsx

A minimal `.xlsx` writer for PHP. One file, no dependency, **no PHP extension** — not even `ZipArchive`.

```php
require 'src/App_Xlsx.class.php';

$x = new App_Xlsx('Report');
$x->add_row(['Reference', 'Telephone', 'Month',   'Amount']);
$x->add_row(['ABC123',    '07700 900123', '2026-12', 1234.56]);
$x->download('report.xlsx');
```

## Why this exists

CSV loses data the moment Excel opens it.

| What you write | What Excel shows |
|---|---|
| `07700 900123` | `7700900123` |
| `01653 916304` | `1653916304` |
| `2026-12` | `01/12/2026` |
| `00123` | `123` |
| `1-2` | `02-Jan` |

None of it is recoverable, and quoting the field in the CSV does not help — the damage is done by Excel's import rules, not by the file.

If you are sending a data file to someone who will open it in Excel — a report, a reconciliation file, a regulatory return — a real `.xlsx` is the only way to control what they see.

## Why not PhpSpreadsheet

[PhpSpreadsheet](https://github.com/PHPOffice/PhpSpreadsheet) is excellent and you should use it if you can. Use this instead when you can't:

- The project has no Composer, and adding it is a bigger change than the feature
- The server has no `zip` extension and you don't control the build
- You are working in a legacy codebase where a dependency tree is a liability
- You want to be able to read the whole thing in one sitting before you trust it with a file someone has to sign off

This is ~250 lines. PhpSpreadsheet is a few hundred files. Both write an xlsx.

## Install

Copy `src/App_Xlsx.class.php` into your project. That's it.

If your project has a PSR-style autoloader, rename the file and the class to suit it. The class name here follows the `App_` convention of the codebase it was written in; nothing depends on it.

## Usage

### Cell types

The PHP type of the value decides the cell type:

```php
$x->add_row([
    'ABC123',        // string -> text cell, left exactly as given
    '07700 900123',  // string -> leading zero survives
    '2026-12',       // string -> stays text, not converted to a date
    1234.56,         // float  -> numeric cell, sums in Excel
    42,              // int    -> numeric cell
    '',              // empty  -> empty cell
    null,            // null   -> empty cell
]);
```

That is the whole model. Pass money and counts as numbers, pass references and identifiers as strings, and the file comes out right.

### Output

```php
$x->download('report.xlsx');   // sends headers and echoes the file
$x->save('/tmp/report.xlsx');  // writes to disk
$data = $x->build();           // returns the bytes
```

### Several rows at once

```php
$x->add_rows([
    ['a', 1],
    ['b', 2],
]);
```

### Column letters

```php
App_Xlsx::column_name(0);    // 'A'
App_Xlsx::column_name(26);   // 'AA'
App_Xlsx::column_name(108);  // 'DE'
```

## What it does not do

By design:

- One sheet only
- No styles, fonts, colours, widths or freeze panes
- No formulas
- No merged cells
- No real date cells — pass dates as formatted strings
- No reading, only writing

If you need any of those, use PhpSpreadsheet.

## How it works

An `.xlsx` is a ZIP archive containing five small XML files. This writes those five parts, then builds the ZIP container itself using `pack()` for the headers and `crc32()` for the checksums, with every entry stored uncompressed.

Store-only costs file size and nothing else — Excel reads it identically. It also means no `ZipArchive`, no `zlib`, no shelling out.

Output is deterministic: the same rows produce byte-identical files, so two runs of the same report can be diffed.

## Compatibility

Tested with:

- PHP 7.4 through 8.3
- Excel (Windows and Mac), LibreOffice Calc, Google Sheets, Numbers
- `openpyxl` and other parsers, for automated checks

The XML is escaped for XML 1.0 and control characters are stripped, so a stray byte in a free-text field cannot make Excel declare the file corrupt.

## Tests

```
php tests/test.php
```

Checks cell typing, leading zeros, column naming past Z, XML escaping, zip integrity and determinism.

## Licence

MIT. See [LICENSE](LICENSE).
