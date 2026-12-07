# php-xlsx-writer

A tiny, dependency-free streaming XLSX writer for PHP.

`ext-zip` and `ext-mbstring` are the only requirements — no PhpSpreadsheet, no
Composer runtime dependencies. The writer generates a valid OOXML package from
scratch and streams rows through temporary files, so memory usage stays flat
even for large exports.

---

## English

### Features

- Single-sheet and multi-sheet workbooks.
- Rows are streamed to disk; the full data set is never kept in memory.
- Every value is written as an inline string, so formulas from the data are
  never evaluated and arbitrary values cannot turn into executable cells.
- Automatic column widths (clamped to a readable range).
- Frozen header row and an `AutoFilter` over the used range.
- Header row in bold.
- Safe XML escaping, invalid UTF-8 scrubbing and control-character removal.
- Excel cell length limit (32,767 characters) handled by truncation.
- Sheet names are sanitized (forbidden characters removed), truncated to 31
  characters and de-duplicated (`Sections`, `Sections 2`, ...).

Because every value is stored as an inline string, numbers and dates arrive in
Excel as text. This keeps identifiers such as `000123` or `A-100` exactly as
provided and avoids locale surprises, but it also means Excel will not apply
numeric formatting or arithmetic to them. Format the columns in Excel or
post-process the file if you need real numeric cells.

### Requirements

- PHP 8.1 or newer
- `ext-zip`
- `ext-mbstring`

### Installation

```bash
composer require anton160687/php-xlsx-writer
```

Until the package is listed on Packagist, register the VCS repository first:

```json
{
    "repositories": [
        { "type": "vcs", "url": "https://github.com/anton160687/php-xlsx-writer" }
    ]
}
```

### Usage

```php
<?php

use Anton\Xlsx\Writer;

$rows = (new Writer)->write(
    __DIR__.'/products.xlsx',
    ['SKU', 'Name', 'Price'],
    [
        ['A-100', 'Brake pad', 24.9],
        ['B-200', 'Oil filter', 12.5],
    ],
    'Products',
);

echo $rows; // 2 — data rows written, header excluded
```

Several sheets in one workbook:

```php
<?php

use Anton\Xlsx\Writer;

(new Writer)->writeSheets(__DIR__.'/report.xlsx', [
    [
        'name' => 'Products',
        'headers' => ['SKU', 'Name'],
        'rows' => [['A-100', 'Brake pad']],
    ],
    [
        'name' => 'Sections',
        'headers' => ['Section', 'Code'],
        'rows' => [['Brakes', 'brakes'], ['Filters', 'filters']],
    ],
]);
```

The complete example is available in [`examples/basic.php`](examples/basic.php).

### API

| Method | Description |
| --- | --- |
| `write(string $path, array $headers, iterable $rows, string $sheetName = 'Sheet1'): int` | Writes a single-sheet workbook and returns the number of data rows. |
| `writeSheets(string $path, array $sheets): int` | Writes a workbook from a list of sheets; returns the data row count of the first sheet. |

Each sheet descriptor has the shape
`['name' => string, 'headers' => list<string>, 'rows' => iterable<int, array<int, scalar|null>>]`.

`InvalidArgumentException` is thrown for an empty sheet list or a sheet without
columns. `RuntimeException` is thrown when a temporary file or the target
archive cannot be created.

### Security notes

- Values are always serialized as inline strings, so a cell such as
  `=1+1` is displayed literally and is never executed as a formula.
- Markup is escaped with `ENT_QUOTES | ENT_XML1 | ENT_SUBSTITUTE`, which keeps
  the generated XML valid for any input.
- Invalid UTF-8 is scrubbed and control characters (except tabs and line
  breaks) are stripped before writing.

### Testing

```bash
composer install
composer test
```

### License

MIT — see [LICENSE](LICENSE).

---

## Русский

Компактная потоковая библиотека для записи XLSX на чистом PHP без внешних
зависимостей.

Требуются только `ext-zip` и `ext-mbstring` — ни PhpSpreadsheet, ни
Composer-зависимостей во время работы. Пакет OOXML формируется с нуля, а строки
пишутся через временные файлы, поэтому потребление памяти не растёт вместе с
объёмом выгрузки.

### Возможности

- Один лист или несколько листов в одной книге.
- Потоковая запись строк: весь набор данных не держится в памяти.
- Все значения записываются как inline-строки, поэтому формулы из данных не
  вычисляются и произвольное значение не может стать исполняемой ячейкой.
- Автоматическая ширина колонок с ограничением читаемого диапазона.
- Закреплённая строка заголовка и `AutoFilter` по используемому диапазону.
- Жирная строка заголовка.
- Безопасное экранирование XML, исправление некорректного UTF-8 и удаление
  управляющих символов.
- Учёт лимита длины ячейки Excel (32 767 символов) через усечение.
- Имена листов очищаются от запрещённых символов, обрезаются до 31 символа и
  получают уникальные суффиксы (`Разделы`, `Разделы 2`, ...).

Так как все значения хранятся как inline-строки, числа и даты попадают в Excel
как текст. Это сохраняет идентификаторы вроде `000123` или `A-100` в исходном
виде и избавляет от сюрпризов локали, но Excel не применит к таким ячейкам
числовой формат и арифметику. Отформатируйте колонки в Excel или
постобработайте файл, если нужны настоящие числовые ячейки.

### Требования

- PHP 8.1 или новее
- `ext-zip`
- `ext-mbstring`

### Установка

```bash
composer require anton160687/php-xlsx-writer
```

Пока пакет не опубликован на Packagist, сначала подключите VCS-репозиторий:

```json
{
    "repositories": [
        { "type": "vcs", "url": "https://github.com/anton160687/php-xlsx-writer" }
    ]
}
```

### Использование

```php
<?php

use Anton\Xlsx\Writer;

$rows = (new Writer)->write(
    __DIR__.'/products.xlsx',
    ['Артикул', 'Название', 'Цена'],
    [
        ['A-100', 'Колодка тормозная', 24.9],
        ['B-200', 'Фильтр масляный', 12.5],
    ],
    'Товары',
);

echo $rows; // 2 — количество строк данных без заголовка
```

Несколько листов в одной книге:

```php
<?php

use Anton\Xlsx\Writer;

(new Writer)->writeSheets(__DIR__.'/report.xlsx', [
    [
        'name' => 'Товары',
        'headers' => ['Артикул', 'Название'],
        'rows' => [['A-100', 'Колодка тормозная']],
    ],
    [
        'name' => 'Разделы',
        'headers' => ['Раздел', 'Код'],
        'rows' => [['Тормоза', 'brakes'], ['Фильтры', 'filters']],
    ],
]);
```

Полный пример — в [`examples/basic.php`](examples/basic.php).

### API

| Метод | Описание |
| --- | --- |
| `write(string $path, array $headers, iterable $rows, string $sheetName = 'Sheet1'): int` | Записывает книгу с одним листом и возвращает количество строк данных. |
| `writeSheets(string $path, array $sheets): int` | Записывает книгу из списка листов; возвращает количество строк данных первого листа. |

Каждый лист описывается массивом
`['name' => string, 'headers' => list<string>, 'rows' => iterable<int, array<int, scalar|null>>]`.

`InvalidArgumentException` выбрасывается для пустого списка листов или листа без
колонок. `RuntimeException` — если не удалось создать временный файл или
итоговый архив.

### Безопасность

- Значения всегда пишутся как inline-строки, поэтому ячейка вида `=1+1`
  отображается буквально и никогда не вычисляется как формула.
- Разметка экранируется через `ENT_QUOTES | ENT_XML1 | ENT_SUBSTITUTE`, что
  сохраняет корректность XML для любых входных данных.
- Некорректный UTF-8 исправляется, управляющие символы (кроме табуляции и
  переводов строк) удаляются перед записью.

### Тесты

```bash
composer install
composer test
```

### Лицензия

MIT — см. [LICENSE](LICENSE).
