# Advanced Usage

## Autoload and Facade

```php
use Fazton\Excel;
require 'vendor/autoload.php';
$writer = Excel::create();
$reader = Excel::load(__DIR__ . '/path/to.xlsx');
```

## Writing Multiple Sheets

```php
$writer->renameSheet(0, 'Summary');
$writer->writeData([['KPI', 'Value'], ['Sales', 123]], null, true);
$writer->addSheet('Detail')->writeData([
    ['ID', 'Customer', 'Total'],
    [1, 'Acme', 100.50],
], 'Detail', true, [
    'columnFormats' => ['C' => '#,##0.00'],
]);
$writer->save(__DIR__ . '/output/report.xlsx', 'Xlsx');
```

## Reading with Mapping and Chunks

```php
$rows = Excel::load(__DIR__ . '/output/report.xlsx')
  ->setColumns([
    'A' => ['name' => 'id', 'type' => 'number'],
    'B' => ['name' => 'customer'],
    'C' => ['name' => 'total', 'type' => 'decimal'],
  ])
  ->skipHeader(true)
  ->startWhen('A', 1)
  ->stopWhen('A', 999999)
  ->getData();
```

## Writer Options

| Option                 | Type   | Description                        |
| ---------------------- | ------ | ---------------------------------- |
| `useDiskCaching`       | bool   | Enables disk cache for Xlsx        |
| `diskCachingDir`       | string | Cache directory (defaults to temp) |
| `preCalculateFormulas` | bool   | Precalculates formulas when saving |

## Navigation

- [README](../README.md)
- [Changelog](../CHANGELOG.md)
- [Contribution Guide](./contributing.md)
