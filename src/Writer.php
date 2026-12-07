<?php

declare(strict_types=1);

namespace Anton\Xlsx;

use InvalidArgumentException;
use RuntimeException;
use ZipArchive;

/**
 * Minimal OOXML writer for simple spreadsheet exports.
 *
 * Every value is written as an inline string, so formulas coming from the
 * data are never evaluated and images or links stay plain text. Rows are
 * streamed through temporary files, which keeps memory usage flat for large
 * exports.
 */
final class Writer
{
    private const MAX_CELL_LENGTH = 32767;

    private const MAX_COLUMN_WIDTH = 60;

    private const MIN_COLUMN_WIDTH = 10;

    private const MAX_SHEET_NAME = 31;

    /**
     * Writes a single-sheet workbook.
     *
     * @param  list<string>  $headers
     * @param  iterable<int, array<int, scalar|null>>  $rows
     * @return int Number of data rows written, excluding the header row.
     */
    public function write(string $path, array $headers, iterable $rows, string $sheetName = 'Sheet1'): int
    {
        return $this->writeSheets($path, [[
            'name' => $sheetName,
            'headers' => $headers,
            'rows' => $rows,
        ]]);
    }

    /**
     * Writes a workbook with several sheets. The first sheet is the main one,
     * so its data row count is returned.
     *
     * @param  list<array{name: string, headers: list<string>, rows: iterable<int, array<int, scalar|null>>}>  $sheets
     * @return int Number of data rows on the first sheet.
     */
    public function writeSheets(string $path, array $sheets): int
    {
        if ($sheets === []) {
            throw new InvalidArgumentException('Cannot create a file without sheets.');
        }

        $prepared = [];
        $bodyPaths = [];
        $firstRows = 0;

        try {
            $names = [];

            foreach (array_values($sheets) as $index => $sheet) {
                $headers = array_values($sheet['headers']);
                if ($headers === []) {
                    throw new InvalidArgumentException('Cannot create a sheet without columns.');
                }

                $widths = array_fill(0, count($headers), self::MIN_COLUMN_WIDTH);
                $bodyPath = tempnam(sys_get_temp_dir(), 'xlsx-body-');
                $sheetPath = tempnam(sys_get_temp_dir(), 'xlsx-sheet-');

                if ($bodyPath === false || $sheetPath === false) {
                    throw new RuntimeException('Unable to create a temporary file for the Excel export.');
                }

                $bodyPaths[] = $bodyPath;
                $prepared[] = ['name' => '', 'path' => $sheetPath, 'rows' => 0];

                $dataRows = 0;
                $body = fopen($bodyPath, 'wb');
                if ($body === false) {
                    throw new RuntimeException('Unable to open the temporary Excel file for writing.');
                }

                try {
                    $this->writeRow($body, $headers, 1, true, $widths);

                    foreach ($sheet['rows'] as $row) {
                        $dataRows++;
                        $this->writeRow($body, array_values($row), $dataRows + 1, false, $widths);
                    }
                } finally {
                    fclose($body);
                }

                $this->writeSheet($sheetPath, $bodyPath, $widths, $dataRows);
                @unlink($bodyPath);

                $prepared[$index]['rows'] = $dataRows;
                $prepared[$index]['name'] = $this->sheetName(
                    (string) ($sheet['name'] ?? 'Sheet'.($index + 1)),
                    $names,
                );
                $names[] = $prepared[$index]['name'];

                if ($index === 0) {
                    $firstRows = $dataRows;
                }
            }

            $this->writeArchive($path, $prepared);
        } finally {
            foreach ($bodyPaths as $bodyPath) {
                if (is_file($bodyPath)) {
                    @unlink($bodyPath);
                }
            }
            foreach ($prepared as $sheet) {
                if (is_file($sheet['path'])) {
                    @unlink($sheet['path']);
                }
            }
        }

        return $firstRows;
    }

    /**
     * @param  list<string>  $taken
     */
    private function sheetName(string $name, array $taken): string
    {
        $name = (string) preg_replace('/[:\\\\\/?*\[\]]/u', ' ', $name);
        $name = trim((string) preg_replace('/\s+/u', ' ', $name));
        $name = mb_substr($name, 0, self::MAX_SHEET_NAME);

        if ($name === '') {
            $name = 'Sheet';
        }

        $candidate = $name;
        $suffix = 2;

        while (in_array($candidate, $taken, true)) {
            $tail = ' '.$suffix;
            $candidate = mb_substr($name, 0, self::MAX_SHEET_NAME - mb_strlen($tail)).$tail;
            $suffix++;
        }

        return $candidate;
    }

    /**
     * @param  resource  $handle
     * @param  list<scalar|null>  $values
     * @param  list<int>  $widths
     */
    private function writeRow($handle, array $values, int $rowNumber, bool $header, array &$widths): void
    {
        $cells = '';

        foreach ($values as $index => $value) {
            $text = $this->sanitize($value);

            if ($text === '') {
                continue;
            }

            $widths[$index] = max(
                $widths[$index] ?? self::MIN_COLUMN_WIDTH,
                min(self::MAX_COLUMN_WIDTH, mb_strlen($text) + 2),
            );
            $style = $header ? ' s="1"' : '';
            $cells .= '<c r="'.self::columnName($index).$rowNumber.'" t="inlineStr"'.$style.'>'
                .'<is><t xml:space="preserve">'.$this->escape($text).'</t></is></c>';
        }

        fwrite($handle, '<row r="'.$rowNumber.'">'.$cells.'</row>');
    }

    /**
     * @param  list<int>  $widths
     */
    private function writeSheet(string $sheetPath, string $bodyPath, array $widths, int $dataRows): void
    {
        $sheet = fopen($sheetPath, 'wb');
        if ($sheet === false) {
            throw new RuntimeException('Unable to open the temporary worksheet file.');
        }

        try {
            fwrite($sheet, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>');
            fwrite($sheet, '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">');
            fwrite($sheet, '<sheetViews><sheetView workbookViewId="0">'
                .'<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                .'<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>'
                .'</sheetView></sheetViews><cols>');

            foreach ($widths as $index => $width) {
                $column = $index + 1;
                fwrite($sheet, '<col min="'.$column.'" max="'.$column.'" width="'.$width.'" customWidth="1"/>');
            }

            fwrite($sheet, '</cols><sheetData>');

            $body = fopen($bodyPath, 'rb');
            if ($body === false) {
                throw new RuntimeException('Unable to read the temporary Excel data file.');
            }

            try {
                stream_copy_to_stream($body, $sheet);
            } finally {
                fclose($body);
            }

            fwrite($sheet, '</sheetData>');

            $lastCell = self::columnName(count($widths) - 1).max(1, $dataRows + 1);
            fwrite($sheet, '<autoFilter ref="A1:'.$lastCell.'"/>');
            fwrite($sheet, '</worksheet>');
        } finally {
            fclose($sheet);
        }
    }

    /**
     * @param  list<array{name: string, path: string, rows: int}>  $sheets
     */
    private function writeArchive(string $path, array $sheets): void
    {
        $zip = new ZipArchive;
        if ($zip->open($path, ZipArchive::CREATE | ZipArchive::OVERWRITE) !== true) {
            throw new RuntimeException('Unable to create the Excel file.');
        }

        $contentTypes = '';
        $sheetEntries = '';
        $relationships = '';

        foreach (array_values($sheets) as $index => $sheet) {
            $part = 'sheet'.($index + 1);
            $contentTypes .= '<Override PartName="/xl/worksheets/'.$part.'.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>';
            $sheetEntries .= '<sheet name="'.$this->escape($sheet['name']).'" sheetId="'.($index + 1).'" r:id="rId'.($index + 1).'"/>';
            $relationships .= '<Relationship Id="rId'.($index + 1).'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/'.$part.'.xml"/>';
        }

        $stylesId = 'rId'.(count($sheets) + 1);
        $relationships .= '<Relationship Id="'.$stylesId.'" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';

        $zip->addFromString('[Content_Types].xml', $this->xml(<<<XML
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
            <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
            {$contentTypes}
            <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
            </Types>
            XML));
        $zip->addFromString('_rels/.rels', $this->xml(<<<'XML'
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>
            XML));
        $zip->addFromString('xl/workbook.xml', $this->xml(<<<XML
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <sheets>{$sheetEntries}</sheets>
            </workbook>
            XML));
        $zip->addFromString('xl/_rels/workbook.xml.rels', $this->xml(<<<XML
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            {$relationships}
            </Relationships>
            XML));
        $zip->addFromString('xl/styles.xml', $this->xml(<<<'XML'
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <fonts count="2">
            <font><sz val="11"/><name val="Calibri"/><family val="2"/></font>
            <font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font>
            </fonts>
            <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
            <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
            <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
            <cellXfs count="2">
            <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
            <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
            </cellXfs>
            <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
            </styleSheet>
            XML));
        foreach (array_values($sheets) as $index => $sheet) {
            $zip->addFile($sheet['path'], 'xl/worksheets/sheet'.($index + 1).'.xml');
        }

        if (! $zip->close()) {
            throw new RuntimeException('Unable to save the Excel file.');
        }
    }

    private function xml(string $xml): string
    {
        return ltrim($xml);
    }

    private function sanitize(mixed $value): string
    {
        if ($value === null) {
            return '';
        }

        $text = is_bool($value) ? ($value ? '1' : '0') : (string) $value;

        if (! mb_check_encoding($text, 'UTF-8')) {
            $text = mb_scrub($text, 'UTF-8');
        }

        $text = preg_replace('/[\x00-\x08\x0B\x0C\x0E-\x1F]/u', '', $text) ?? $text;

        if (mb_strlen($text) > self::MAX_CELL_LENGTH) {
            $text = mb_substr($text, 0, self::MAX_CELL_LENGTH - 1).'…';
        }

        return $text;
    }

    private function escape(string $text): string
    {
        return htmlspecialchars($text, ENT_QUOTES | ENT_XML1 | ENT_SUBSTITUTE, 'UTF-8');
    }

    private static function columnName(int $index): string
    {
        $name = '';
        $index++;

        while ($index > 0) {
            $remainder = ($index - 1) % 26;
            $name = chr(65 + $remainder).$name;
            $index = intdiv($index - 1, 26);
        }

        return $name;
    }
}
