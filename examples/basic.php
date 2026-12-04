<?php
/**
 * The problem this solves, in one file.
 *
 *   php examples/basic.php
 *
 * Writes example.xlsx next to this script. Open it in Excel and check that the
 * telephone number still starts with a zero and the month is still a month.
 */

require __DIR__ . '/../src/App_Xlsx.class.php';

$x = new App_Xlsx('Report');

$x->add_row(['Reference', 'Telephone', 'Month', 'Net', 'IPT', 'Gross']);

$rows = [
    ['ABC123', '07700 900123', '2026-12', 129.60, 31.10, 160.70],
    ['ABC124', '01653 916304', '2026-12', 222.44, 43.64, 266.08],
    ['ABC125', '00441234567', '2026-12', -76.54, -20.07, -96.61],
];

foreach ($rows as $row) {
    $x->add_row($row);
}

$path = __DIR__ . '/example.xlsx';
$x->save($path);

echo "Written: $path\n";
echo "\n";
echo "In Excel you should see:\n";
echo "  - telephone numbers that still start with 0\n";
echo "  - a Month column reading 2026-12, not a date\n";
echo "  - Net, IPT and Gross as numbers you can sum\n";
echo "\n";
echo "Save the same data as a CSV and open that, and none of the first two hold.\n";
