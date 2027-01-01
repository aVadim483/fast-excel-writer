<?php

use avadim\FastExcelWriter\Charts\Axis;
use avadim\FastExcelWriter\Charts\DataSeries;
use avadim\FastExcelWriter\Charts\DataSeriesValues;
use avadim\FastExcelWriter\Excel;
use avadim\FastExcelWriter\FormulaConverter;
use avadim\FastExcelWriter\Sheet;
use avadim\FastExcelWriter\Style\Style;
use PHPUnit\Framework\TestCase;

require_once __DIR__ . '/bootstrap.php';

class StaticAnalysisTest extends TestCase
{
    public function testExistingOverridesCanReadTheOptionalStyleFlag(): void
    {
        $sheet = new class('Test') extends Sheet {
            public $flag;

            public function addCellStyle(string $cellAddr, $style, $flag = false): Sheet
            {
                $this->flag = $flag;

                return $this;
            }
        };
        $style = new class extends Style {
            public $flag;

            protected function _setStyleOptions(string $primaryKey, array $options, $flag = false)
            {
                $this->flag = $flag;
            }
        };
        $style->setBorder('thin');
        $sheet->addStyle('A1', $style);
        self::assertTrue($style->flag);
        self::assertTrue($sheet->flag);
    }

    public function testNumericColumnStrings(): void
    {
        self::assertSame([2], Excel::colNumberRange('2'));
        self::assertSame(['J'], Excel::colLetterRange('10'));
        self::assertSame([2, 3, 4], Excel::colNumberRange('2:4'));
    }

    public function testAxisOrientationUpdatesWriterOptions(): void
    {
        $axis = new Axis();
        $axis->setAxisOrientation('maxMin');
        self::assertSame('maxMin', $axis->getAxisOptionsProperty('orientation'));
    }

    public function testCategoryValuesKeepTheirIdentityAndCanBeReadAsLabels(): void
    {
        $series = new DataSeries(null);
        $values = new DataSeriesValues('A1:A3');
        $series->setCategoryAxisLabels([$values, 'B1:B2']);
        self::assertSame($values, $series->getCategoryAxisLabels()[0]);
        self::assertSame('=$A$1:$A$3', $series->getCategoryAxisLabelsByIndex(0)->getDataSource());
        self::assertSame(2, $series->getCategoryAxisLabelsByIndex(1)->getPointCount());
        self::assertNull($series->getCategoryAxisLabelsByIndex(2));
    }

    public function testRowDataStyleRangeMatchesIndividualRows(): void
    {
        $sheet = Excel::create()->sheet();
        $style = ['font-style' => 'bold'];
        $sheet->setRowDataStyleArray([1 => $style, '2:4' => $style]);
        self::assertNotEmpty($sheet->rowStyles[0]);
        self::assertSame(array_fill(0, 4, $sheet->rowStyles[0]), $sheet->rowStyles);
    }

    public static function localizedNames(): array
    {
        return [
            ['it', 'MEDIA', 'AVERAGE'], ['it', 'STRINGA.ESTRAI', 'MID'],
            ['no', 'ERF', 'ISERR'], ['no', 'ERFEIL', 'ISERROR'],
            ['tr', 'TOPÖDENENFAİZ', 'CUMIPMT'], ['tr', 'TOPANAPARA', 'CUMPRINC'],
            ['tr', 'GD', 'FV'], ['tr', 'AİÇVERİMORANI', 'XIRR'],
            ['tr', 'ANA_PARA_ÖDEMESİ', 'PPMT'], ['tr', 'ANBD', 'XNPV'],
            ['tr', 'BUL', 'FIND'], ['tr', 'BULB', 'FINDB'],
            ['tr', 'MBUL', 'SEARCH'], ['tr', 'ARAB', 'SEARCHB'],
        ];
    }

    /** @dataProvider localizedNames */
    public function testLocalizedFunctions(string $locale, string $name, string $english): void
    {
        $settings = require __DIR__ . '/../src/FastExcelWriter/locale/' . $locale . '/settings.php';
        $converter = new FormulaConverter($settings['functions']);
        $converter->excel = Excel::create();
        self::assertSame($english . '(A1)', $converter->normalize('=' . $name . '(A1)', [1, 1]));
        self::assertSame('(' . $english . '(A1))+"' . $name . '("', $converter->normalize('=(' . $name . '(A1))+"' . $name . '("', [1, 1]));
    }
}
