<?php

declare(strict_types=1);

use avadim\FastExcelWriter\Conditional\Conditional;
use avadim\FastExcelWriter\Excel;
use avadim\FastExcelWriter\Exceptions\ExceptionAddress;
use avadim\FastExcelWriter\Options;
use avadim\FastExcelWriter\RichText\RichText;
use avadim\FastExcelWriter\Writer\Writer;
use PHPUnit\Framework\TestCase;

final class WorkbookLimitsTest extends TestCase
{
    private function inspect(Excel $excel, callable $check): void
    {
        $file = sys_get_temp_dir() . '/' . uniqid('limits_', true) . '.xlsx';
        $zip = new ZipArchive();
        try {
            $excel->save($file);
            self::assertTrue($zip->open($file));
            try {
                $check($zip, $zip->getFromName('xl/worksheets/sheet1.xml'));
            }
            finally {
                $zip->close();
            }
        }
        finally {
            if (is_file($file)) {
                unlink($file);
            }
        }
    }

    private function reject(callable $write): void
    {
        try {
            $write();
            self::fail('Out-of-range write accepted');
        }
        catch (ExceptionAddress $e) {
            self::assertNotSame('', $e->getMessage());
        }
    }

    public function testRowBoundsAndRecovery(): void
    {
        $excel = Excel::create();
        $s = $excel->sheet()->setTopLeftCell('XFD1');
        $this->reject(fn() => $s->writeRow(['bad', 'overflow']));
        $this->reject(fn() => $s->writeRow([1], null, [1 => ['format' => '@']]));
        $s->writeRow(['last']);
        $this->reject(fn() => $s->writeRow(['bad', 'overflow']));
        $s->writeRow(['next']);
        $this->inspect($excel, function ($zip, $xml) {
            self::assertStringContainsString('r="XFD1"', $xml);
            self::assertStringContainsString('r="XFD2"', $xml);
            self::assertStringNotContainsString('bad', $xml);
        });
    }

    public function testLastRow(): void
    {
        $excel = Excel::create();
        $s = $excel->sheet()->setTopLeftCell('XFD1048576');
        $s->writeRow([1]);
        $this->reject(fn() => $s->writeRow([2]));
        $this->inspect($excel, function ($zip, $xml) {
            self::assertStringContainsString('r="XFD1048576"', $xml);
            self::assertStringNotContainsString('1048577', $xml);
        });
    }

    public function testDirectAddresses(): void
    {
        $s = Excel::create()->sheet();
        $this->reject(fn() => $s->writeTo('XFE1', 1));
        $this->reject(fn() => $s->setValue([1, 1048577], 1));
        $this->reject(fn() => $s->makeArea('A1:XFE2'));
        $this->reject(fn() => $s->mergeCells('A1:XFE2'));
        $this->reject(fn() => $s->writeArrayTo('XFD1', [[1, 2]]));
        $this->reject(fn() => $s->cell(['row' => 0, 'col' => 1]));
    }

    public function testBatchAndAreaBounds(): void
    {
        $excel = Excel::create();
        $s = $excel->sheet()->setTopLeftCell('XFD1');
        $this->reject(fn() => $s->writeCells([1, 2]));
        $s->writeCell('ok');
        $this->reject(fn() => $s->writeCell('overflow'));
        $this->reject(fn() => $s->setRowHeight(1048577, 10));
        $area = $s->makeArea('XFD2:XFD3');
        $this->reject(fn() => $area->writeRow([1, 2]));
        $area->writeCell('area');
        $this->reject(fn() => $area->writeCell('overflow'));
        $this->inspect($excel, function ($zip, $xml) {
            self::assertStringContainsString('>ok</t>', $xml);
            self::assertStringContainsString('>area</t>', $xml);
            self::assertStringNotContainsString('overflow', $xml);
        });
    }

    public function testDefaultFormulaEscapes(): void
    {
        $excel = Excel::create();
        $excel->sheet()->writeRow(['=1+2', '\=1+2', '\\\\=1+2']);
        $this->inspect($excel, function ($zip, $xml) {
            self::assertStringContainsString('<f>1+2</f>', $xml);
            self::assertStringContainsString('>=1+2</t>', $xml);
            self::assertStringContainsString('>\=1+2</t>', $xml);
        });
    }

    public function testLiteralSharedStringsAndColumnFormula(): void
    {
        $seen = [];
        $excel = Excel::create(null, ['auto_detect_formula' => false, 'shared_string' => true]);
        $excel->setAutoWidthFormatter(function ($value) use (&$seen) {
            $seen[] = $value;
            return null;
        });
        $excel->sheet()->setColWidthAuto('A:B')->setColFormula('C', '=1+2')->writeRow(['=x', '\=y']);
        $this->inspect($excel, function ($zip, $xml) {
            $strings = $zip->getFromName('xl/sharedStrings.xml');
            self::assertStringContainsString('>=x</t>', $strings);
            self::assertStringContainsString('>\=y</t>', $strings);
            self::assertStringContainsString('<f>1+2</f>', $xml);
        });
        self::assertSame(['=x', '\=y'], $seen);
    }

    public function testSheetLookup(): void
    {
        $excel = new Excel();
        self::assertNull($excel->sheet());
        $this->expectException(\avadim\FastExcelWriter\Exceptions\Exception::class);
        $excel->sheet('missing');
    }

    public function testAutoFilterRecovery(): void
    {
        $s = Excel::create()->sheet()->setAutoFilter('B2:C4');
        foreach ([[-1, 1], [1048577, 1], [1, 16385], [1, 0]] as $args) {
            $this->reject(fn() => $s->setAutoFilter(...$args));
            self::assertSame('B2:C4', $s->autoFilter);
            self::assertSame('$B$2:$C$4', $s->absoluteAutoFilter);
        }
        self::assertNull($s->setAutoFilter(0)->autoFilter);
    }

    public function testCellAddress(): void
    {
        $excel = Excel::create();
        $excel->sheet()->cell(['row' => 2, 'col' => 3])->writeCell(42);
        $this->inspect($excel, function ($zip, $xml) {
            self::assertStringContainsString('r="C2"', $xml);
        });
    }

    public function testOffsetHeaderStyle(): void
    {
        $excel = Excel::create();
        $excel->sheet()->setTopLeftCell('C2')->writeCell('prev')
            ->writeHeader(['Num' => ['format' => '0.00']], null, [2 => ['font-style' => 'bold']])
            ->writeRow([12]);
        $this->inspect($excel, function ($zip, $xml) {
            $id = (int)simplexml_load_string($xml)->sheetData->row[2]->c['s'];
            $styles = simplexml_load_string($zip->getFromName('xl/styles.xml'));
            $xf = $styles->cellXfs->xf[$id];
            self::assertGreaterThan(0, (int)$xf['numFmtId']);
            self::assertTrue(isset($styles->fonts->font[(int)$xf['fontId']]->b));
        });
    }

    public function testEpoch(): void
    {
        $tz = date_default_timezone_get();
        try {
            date_default_timezone_set('UTC');
            foreach ([0, '0', '1970-01-01'] as $date) {
                self::assertEquals(25569, Writer::convertDateTime($date));
            }
            self::assertEquals(45292, Writer::convertDateTime('1704067200'));
            self::assertFalse(Writer::convertDateTime('invalid'));
        }
        finally {
            date_default_timezone_set($tz);
        }
    }

    public function testDefinedNames(): void
    {
        $excel = Excel::create(['A', 'B']);
        $excel->addDefinedName('Rate', 'A!B1')->addDefinedName('rate', 'A!B2')
            ->addDefinedName('Rate', 'A!B3', ['localSheetId' => 0])
            ->addDefinedName('Rate', 'B!B4', ['localSheetId' => 1]);
        self::assertEqualsCanonicalizing(['A!B2', 'A!B3', 'B!B4'], array_column($excel->getDefinedNames(), '_value'));
    }

    public function testPrecision(): void
    {
        $old = ini_set('precision', '14');
        try {
            foreach ([1.23456789012345e-25, 1.23456789012345e25] as $v) {
                self::assertSame($v, (float)Writer::floatStr($v));
            }
        }
        finally {
            ini_set('precision', $old);
        }
    }

    public function testRichTextLimit(): void
    {
        foreach ([32766, 32767, 32768] as $size) {
            $prefix = str_repeat('Я', $size - 2);
            $rich = (new RichText())->addText($prefix)->addText('&Z')->setBold();
            $xml = simplexml_load_string('<si>' . $rich->outXml() . '</si>');
            self::assertSame($prefix . ($size > 32767 ? '&' : '&Z'), (string)$xml->r[0]->t . (string)$xml->r[1]->t);
            self::assertTrue(isset($xml->r[1]->rPr->b));
            self::assertSame('&Z', $rich->fragment(1)->getText());
        }
        $rich = (new RichText())->addText(str_repeat('a', 32767))->addText('overflow');
        self::assertStringNotContainsString('overflow', $rich->outXml());
    }

    public function testDifferentialStyles(): void
    {
        $excel = Excel::create(['Main', 'Limits']);
        $s = $excel->sheet()->writeRow([1, 2, 3]);
        $s->addConditionalFormatting('A1', Conditional::equals(1));
        $s->addConditionalFormatting('B1', Conditional::equals(2, []));
        $s->addConditionalFormatting('C1', Conditional::equals(3)->setFontColor('#000000'));
        $s->addConditionalFormatting('D1', Conditional::greaterThan('=Limits!$A$1')->setFillColor('#ffffff'));
        $this->inspect($excel, function ($zip, $xml) {
            $styles = simplexml_load_string($zip->getFromName('xl/styles.xml'));
            $dxfs = $styles->dxfs->dxf;
            self::assertCount(0, $dxfs[0]->children());
            self::assertTrue(isset($dxfs[1]->font));
            self::assertFalse(isset($dxfs[1]->fill));
            self::assertStringContainsString('<x14:dxf><fill>', $xml);
        });
    }

    public function testLiteralStrings(): void
    {
        $excel = Excel::create(null, Options::create()->autoDetectFormula(false));
        $s = $excel->sheet()->setColWidthAuto('A:C');
        $s->writeRow(['=1+2', '\=2', '\\\\=3', ['=4', 4]]);
        $s->setFormula('E1', '5');
        $this->inspect($excel, function ($zip, $xml) {
            foreach (['=1+2', '\=2', '\\\\=3'] as $text) {
                self::assertStringContainsString('>' . $text . '</t>', $xml);
            }
            self::assertStringContainsString('<f>4</f><v>4</v>', $xml);
            self::assertStringContainsString('<f>5</f>', $xml);
        });
    }

    public function testCompression(): void
    {
        foreach ([0, 1, 6, 9] as $level) {
            $excel = Excel::create(null, Options::create()->compressionLevel($level));
            $excel->sheet()->writeRow([str_repeat('data', 1000)]);
            $this->inspect($excel, function ($zip, $xml) use ($level) {
                self::assertStringContainsString(str_repeat('data', 1000), $xml);
                self::assertSame($level ? ZipArchive::CM_DEFLATE : ZipArchive::CM_STORE,
                    $zip->statName('xl/worksheets/sheet1.xml')['comp_method']);
            });
        }
        $this->expectException(InvalidArgumentException::class);
        Excel::create(null, ['compression_level' => 10]);
    }
}
