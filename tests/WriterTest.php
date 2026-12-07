<?php

declare(strict_types=1);

namespace Anton\Xlsx\Tests;

use Anton\Xlsx\Writer;
use DOMDocument;
use InvalidArgumentException;
use PHPUnit\Framework\TestCase;
use ZipArchive;

final class WriterTest extends TestCase
{
    public function test_it_writes_valid_xlsx_with_escaped_strings(): void
    {
        $path = tempnam(sys_get_temp_dir(), 'xlsx-test-');
        $this->assertIsString($path);

        try {
            $rows = (new Writer)->write($path, ['Name', 'Value'], [
                ['Product <1> & "test"', "first\nsecond"],
                ['', 'value'],
            ]);

            $this->assertSame(2, $rows);

            $zip = new ZipArchive;
            $this->assertTrue($zip->open($path) === true);

            foreach ([
                '[Content_Types].xml',
                '_rels/.rels',
                'xl/workbook.xml',
                'xl/_rels/workbook.xml.rels',
                'xl/styles.xml',
                'xl/worksheets/sheet1.xml',
            ] as $part) {
                $xml = $zip->getFromName($part);
                $this->assertIsString($xml, $part);
                $document = new DOMDocument;
                $this->assertTrue($document->loadXML($xml), $part);
            }

            $sheet = $zip->getFromName('xl/worksheets/sheet1.xml');
            $zip->close();

            $this->assertIsString($sheet);
            $this->assertStringContainsString('Product &lt;1&gt; &amp; &quot;test&quot;', $sheet);
            $this->assertStringContainsString('<autoFilter ref="A1:B3"/>', $sheet);
            $this->assertStringContainsString('<pane ySplit="1"', $sheet);
        } finally {
            if (is_file($path)) {
                @unlink($path);
            }
        }
    }

    public function test_it_writes_multiple_sheets_with_sanitized_names(): void
    {
        $path = tempnam(sys_get_temp_dir(), 'xlsx-test-');
        $this->assertIsString($path);

        try {
            $rows = (new Writer)->writeSheets($path, [
                ['name' => 'Products', 'headers' => ['Name'], 'rows' => [['Bolt']]],
                ['name' => 'Sections', 'headers' => ['Section', 'Code'], 'rows' => [['Parts', 'parts'], ['Engine', 'engine']]],
                ['name' => 'Sections', 'headers' => ['Section'], 'rows' => []],
            ]);

            $this->assertSame(1, $rows);

            $zip = new ZipArchive;
            $this->assertTrue($zip->open($path) === true);

            foreach ([
                'xl/workbook.xml',
                'xl/_rels/workbook.xml.rels',
                'xl/worksheets/sheet1.xml',
                'xl/worksheets/sheet2.xml',
                'xl/worksheets/sheet3.xml',
            ] as $part) {
                $xml = $zip->getFromName($part);
                $this->assertIsString($xml, $part);
                $document = new DOMDocument;
                $this->assertTrue($document->loadXML($xml), $part);
            }

            $workbook = $zip->getFromName('xl/workbook.xml');
            $second = $zip->getFromName('xl/worksheets/sheet2.xml');
            $relationship = $zip->getFromName('xl/_rels/workbook.xml.rels');
            $zip->close();

            $this->assertIsString($workbook);
            $this->assertIsString($second);
            $this->assertIsString($relationship);
            $this->assertStringContainsString('<sheet name="Products" sheetId="1" r:id="rId1"/>', $workbook);
            $this->assertStringContainsString('<sheet name="Sections" sheetId="2" r:id="rId2"/>', $workbook);
            $this->assertStringContainsString('name="Sections 2" sheetId="3"', $workbook);
            $this->assertStringContainsString('styles.xml', $relationship);
            $this->assertStringContainsString('Parts', $second);
            $this->assertStringContainsString('engine', $second);
        } finally {
            if (is_file($path)) {
                @unlink($path);
            }
        }
    }

    public function test_it_rejects_empty_sheet_list(): void
    {
        $this->expectException(InvalidArgumentException::class);

        (new Writer)->writeSheets(tempnam(sys_get_temp_dir(), 'xlsx-test-'), []);
    }

    public function test_it_rejects_sheet_without_headers(): void
    {
        $this->expectException(InvalidArgumentException::class);

        (new Writer)->writeSheets(tempnam(sys_get_temp_dir(), 'xlsx-test-'), [
            ['name' => 'Empty', 'headers' => [], 'rows' => []],
        ]);
    }
}
