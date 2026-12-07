<?php

declare(strict_types=1);

require __DIR__.'/../vendor/autoload.php';

use Anton\Xlsx\Writer;

$rows = (new Writer)->writeSheets(__DIR__.'/report.xlsx', [
    [
        'name' => 'Products',
        'headers' => ['SKU', 'Name', 'Price'],
        'rows' => [
            ['A-100', 'Brake pad', 24.9],
            ['B-200', 'Oil filter', 12.5],
        ],
    ],
    [
        'name' => 'Sections',
        'headers' => ['Section', 'Code'],
        'rows' => [
            ['Brakes', 'brakes'],
            ['Filters', 'filters'],
        ],
    ],
]);

echo "Wrote {$rows} product rows to examples/report.xlsx".PHP_EOL;
