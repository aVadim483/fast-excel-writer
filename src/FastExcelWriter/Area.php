<?php

namespace avadim\FastExcelWriter;

use avadim\FastExcelWriter\Exceptions\Exception;
use avadim\FastExcelWriter\Exceptions\ExceptionAddress;
use avadim\FastExcelWriter\Style\Style;

/**
 * Class Area
 *
 * @phpstan-import-type CellValue from Sheet
 * @phpstan-import-type RowValues from Sheet
 * @phpstan-import-type CellAddress from Sheet
 *
 * @method Area applyRowHeight(float $height)
 * @method Area applyBorder(string $style, ?string $color = '#000000')
 * @method Area applyBorderLeft(string $style, ?string $color = '#000000')
 * @method Area applyBorderRight(string $style, ?string $color = '#000000')
 * @method Area applyBorderTop(string $style, ?string $color = '#000000')
 * @method Area applyBorderBottom(string $style, ?string $color = '#000000')
 * @method Area applyBorderOuter(string $style, ?string $color = '#000000')
 * @method Area applyBorderInner(string $style, ?string $color = '#000000')
 * @method Area applyOuterBorder(string $style, ?string $color = '#000000')
 * @method Area applyInnerBorder(string $style, ?string $color = '#000000')
 * @method Area applyFont(string $fontName, ?int $fontSize = null, ?string $fontStyle = null, ?string $fontColor = null)
 * @method Area applyFontName(string $fontName)
 * @method Area applyFontSize(float $fontSize)
 * @method Area applyFontStyle(string $fontStyle)
 * @method Area applyFontStyleBold()
 * @method Area applyFontStyleItalic()
 * @method Area applyFontStyleUnderline(?bool $double = false)
 * @method Area applyFontStyleStrikethrough()
 * @method Area applyFontColor(string $fontColor)
 * @method Area applyColor(string $color)
 * @method Area applyFillColor(string $color)
 * @method Area applyBgColor(string $color)
 * @method Area applyTextAlign(string $textAlign, ?string $verticalAlign = null)
 * @method Area applyVerticalAlign(string $verticalAlign)
 * @method Area applyTextCenter()
 * @method Area applyTextWrap(bool $textWrap)
 * @method Area applyTextColor(string $color)
 * @method Area applyFormat($format)
 * @method Area applyUnlock(?bool $unlock = true)
 * @method Area applyHide(?bool $hide = true)
 *
 * @package avadim\FastExcelWriter
 */
class Area
{
    /** @var Sheet */
    protected Sheet $sheet;

    /** @var array[]  */
    protected array $coord;

    /** @var array  */
    protected array $dimension = [];

    /** @var string */
    protected $range;

    /** @var int  */
    protected int $index = -1;

    protected int $currentColNum;

    protected int $currentRowNum;

    /**
     * Area constructor
     *
     * @param Sheet $sheet
     * @param string|array $range
     */
    public function __construct(Sheet $sheet, $range)
    {
        if (is_string($range) && preg_match('/^(-)?R(\d+)(-)?C(\d+)/i', $range)) {
            $offset = $range;
            $range = 'A' . ($sheet->rowCountWritten + 1);
            $dimension = Excel::rangeDimensionRelative($range, $offset, true);
        }
        else {
            $dimension = Excel::rangeDimension($range, true);
        }
        if ($dimension['rowNum1'] <= $sheet->rowCountWritten) {
            throw new Exception("Cannot make area range $range (row number must be greater than written rows)");
        }

        $this->sheet = $sheet;
        $this->dimension = $dimension;
        $coord = [
            ['row' => $this->dimension['rowNum1'], 'col' => $this->dimension['colNum1']],
            ['row' => $this->dimension['rowNum2'], 'col' => $this->dimension['colNum2']]
        ];
        $this->range = $this->dimension['range'];
        $this->currentRowNum = $this->dimension['rowNum1'];
        $this->currentColNum = $this->dimension['colNum1'];

        $this->setCoord($coord);
        $this->moveTo($dimension['cell1']);
    }

    /**
     * @param array $coord
     *
     * @return $this
     */
    public function setCoord(array $coord): Area
    {
        $this->coord = [];
        foreach($coord as $addr) {
            if (isset($addr['row'], $addr['col'])) {
                $row = $addr['row'];
                $col = $addr['col'];
            }
            else {
                [$col, $row] = $addr;
            }
            $this->coord[] = ['row' => $row, 'col' => $col];
        }
        return $this;
    }

    /**
     * Set index of area in the sheet
     *
     * @param int $index
     *
     * @return $this
     */
    public function setIndex(int $index): Area
    {
        $this->index = $index;

        return $this;
    }

    /**
     * Get index of area in the sheet
     *
     * @return int
     */
    public function getIndex(): int
    {
        return $this->index;
    }

    /**
     * @return array[]
     */
    public function getCoord(): array
    {
        return $this->coord;
    }

    /**
     * @return string
     */
    public function getBeginAddress(): string
    {
        $coord = $this->getCoord();

        return Excel::cellAddress($coord[0]['row'], $coord[0]['col']);
    }

    /**
     * @return string
     */
    public function getEndAddress(): string
    {
        $coord = $this->getCoord();

        return Excel::cellAddress($coord[1]['row'], $coord[1]['col']);
    }

    /**
     * Returns the address of a cell offset from the top-left corner of the area
     *
     * @param int|array $offset Column offset, or [rowOffset, colOffset] / ['row' => .., 'col' => ..]
     *
     * @return string
     */
    public function getOffsetAddress($offset): string
    {
        $coord = $this->getCoord();
        if (is_array($offset)) {
            $rowOffset = (int)($offset['row'] ?? ($offset[0] ?? 0));
            $colOffset = (int)($offset['col'] ?? ($offset[1] ?? 0));
        }
        else {
            $rowOffset = 0;
            $colOffset = (int)$offset;
        }

        return Excel::cellAddress($coord[0]['row'] + $rowOffset, $coord[0]['col'] + $colOffset);
    }

    /**
     * @param string|array $cellAddress
     * @param array|null $index
     * @param array|null $offset
     *
     * @return bool
     */
    protected function _validateAddressRange(&$cellAddress, ?array &$index = null, ?array &$offset = null): bool
    {
        if ($cellAddress) {
            if (is_string($cellAddress)) {
                $offset = null;
                $cellAddress = strtoupper($cellAddress);
                if ($this->sheet->excel->isR1C1() && strpos($cellAddress, 'R') === 0 && strpos($cellAddress, 'C')) {
                    $offset = Excel::rangeRelOffsets($cellAddress);
                }
                if ($offset && isset($offset[0], $offset[1], $offset[2], $offset[3])) {
                    $dim = Excel::rangeDimensionRelative($this->dimension['cell1'], $offset, true);
                    if (strpos($cellAddress, ':')) {
                        $cellAddress = $dim['cell1'] . ':' . $dim['cell2'];
                    }
                    else {
                        $cellAddress = $dim['cell1'];
                    }
                    $index = ['row' => $dim['row'], 'col' => $dim['col']];
                    return true;
                }
                $dimension = Excel::rangeDimension($cellAddress, true);
                if ($dimension) {
                    $idxAddress = ['row' => $dimension['row'], 'col' => $dimension['col']];
                }
                else {
                    $idxAddress = ['row' => -1, 'col' => -1];
                }

            }
            else {
                // $cellAddress is array
                if (isset($cellAddress[0], $cellAddress[1])) {
                    $cellAddress = ['col' => $cellAddress[0], 'row' => $cellAddress[1]];
                }
                $idxAddress = $cellAddress;
            }
            if ($idxAddress['row'] < $this->coord[0]['row'] || $idxAddress['row'] > $this->coord[1]['row']
                || $idxAddress['col'] < $this->coord[0]['col'] || $idxAddress['col'] > $this->coord[1]['col']) {
                throw new ExceptionAddress('Cell at row ' . $idxAddress['row'] . ', column ' . $idxAddress['col'] . ' is outside area ' . $this->range);
            }
            $index = $idxAddress;
            return true;
        }
        return false;
    }

    /**
     * Write a value to the cell and move pointer to the next cell
     *
     * @example
     * writeTo('A2', $value)
     * writeTo(['col' => 3, 'row' => 1], $value) - equals to 'C1'
     * writeTo('A2:C2', $value) - merge cells and write value
     *
     * @param string|array $cellAddress
     * @param mixed $value
     * @param array|Style|null $style
     *
     * @return $this
     * @phpstan-param CellAddress $cellAddress
     * @phpstan-param CellValue $value
     */
    public function writeTo($cellAddress, $value, $style = null): Area
    {
        if ($this->_validateAddressRange($cellAddress)) {
            $this->sheet->setValue($cellAddress, $value, $style);
            $this->nextCell();
        }

        return $this;
    }

    /**
     * Write 2d array from the specified cell
     *
     * @param $topLeftCell
     * @param array $data
     *
     * @return $this
     *
     * @example
     * writeArrayTo('A2', $data)
     * writeArrayTo(['col' => 3, 'row' => 1], $data) - equals to 'C1'
     * writeArrayTo('A2:C2', $data) - merge cells and write value
     *
     * @phpstan-param array<array-key, RowValues> $data
     */
    public function writeArrayTo($topLeftCell, array $data): Area
    {
        if (preg_match('/^([a-z]+)(\d+)$/i', $topLeftCell, $m)) {
            $col = $m[1];
            $row = (int)$m[2];
            $start = Excel::colNumber($col);
            foreach ($data as $rowData) {
                $end = ['row' => $row++, 'col' => $start + max(0, count($rowData) - 1)];
                $this->_validateAddressRange($end);
            }
            $row = (int)$m[2];
            foreach ($data as $rowData) {
                $this->moveTo($col . ($row++));
                foreach ($rowData as $cellValue) {
                    $this->writeCell($cellValue);
                }
            }
        }

        return $this;
    }

    /**
     * Write a value to the cell
     *
     * @example
     * setValue('A2', $value)
     * setValue(['col' => 3, 'row' => 1], $value) - equals to 'C1'
     * setValue('A2:C2', $value) - merge cells and write value
     *
     * @param string|array $cellAddress
     * @param mixed $value
     * @param array|Style|null $style
     *
     * @return $this
     * @phpstan-param CellAddress $cellAddress
     * @phpstan-param CellValue $value
     */
    public function setValue($cellAddress, $value, $style = null): Area
    {
        if ($this->_validateAddressRange($cellAddress)) {
            $this->sheet->setValue($cellAddress, $value, $style);
        }

        return $this;
    }

    /**
     * Write a formula to the cell
     *
     * @param string|array $cellAddress
     * @param mixed $value
     * @param array|Style|null $style
     *
     * @return $this
     */
    public function setFormula($cellAddress, $value, $style = null): Area
    {
        if ($this->_validateAddressRange($cellAddress)) {
            $this->sheet->setFormula($cellAddress, $value, $style);
        }

        return $this;
    }

    /**
     * Set a style (old styles will be replaced)
     *
     * @param string|array $cellAddress
     * @param array|Style $style
     *
     * @return $this
     */
    public function setStyle($cellAddress, $style): Area
    {
        if ($this->_validateAddressRange($cellAddress)) {
            $this->sheet->setStyle($cellAddress, $style);
        }
        return $this;
    }

    /**
     * New style will be added to old style (if they exist)
     *
     * @param string|array $cellAddress
     * @param array|Style $style
     *
     * @return $this
     */
    public function addStyle($cellAddress, $style): Area
    {
        if ($this->_validateAddressRange($cellAddress)) {
            $this->sheet->addStyle($cellAddress, $style);
        }
        return $this;
    }

    /**
     * Set the format of values (old styles will be replaced)
     *
     * @param string|array $cellAddress
     * @param string $format
     *
     * @return $this
     */
    public function setFormat($cellAddress, string $format): Area
    {
        if (is_string($cellAddress) && $this->_validateAddressRange($cellAddress)) {
            $this->sheet->setStyle($cellAddress, ['format' => $format], true);
        }
        return $this;
    }

    /**
     * Set text color
     *
     * @param string|array $cellAddress
     * @param string $color
     *
     * @return $this
     */
    public function setColor($cellAddress, string $color): Area
    {
        if (is_string($cellAddress) && $this->_validateAddressRange($cellAddress)) {
            $this->sheet->setStyle($cellAddress, ['font-color' => $color], true);
        }
        return $this;
    }

    /**
     * Set background color
     *
     * @param string|array $cellAddress
     * @param string $color
     *
     * @return $this
     */
    public function setBackgroundColor($cellAddress, string $color): Area
    {
        if (is_string($cellAddress) && $this->_validateAddressRange($cellAddress)) {
            $this->sheet->setStyle($cellAddress, ['fill-color' => $color], true);
        }
        return $this;
    }

    /**
     * Set text color, alias of setColor()
     *
     * @param string|array $cellAddress
     * @param string $color
     *
     * @return $this
     */
    public function setFgColor($cellAddress, string $color): Area
    {
        return $this->setColor($cellAddress, $color);
    }

    /**
     * Set background color, alias of setBackgroundColor()
     *
     * @param string|array $cellAddress
     * @param string $color
     *
     * @return $this
     */
    public function setBgColor($cellAddress, string $color): Area
    {
        return $this->setBackgroundColor($cellAddress, $color);
    }

    /**
     * Set outer border
     *
     * @param string|array $range
     * @param string|array|Style $style
     *
     * @return $this
     */
    public function setOuterBorder($range, $style): Area
    {
        if (is_string($range) && $this->_validateAddressRange($range)) {
            $this->sheet->setOuterBorder($range, $style);
        }
        return $this;
    }

    /**
     * @param array|string $range
     *
     * @return $this
     */
    public function withRange($range): Area
    {
        if ($this->_validateAddressRange($range)) {
            $this->sheet->withRange($range);
        }

        return $this;
    }

    /**
     * Move the cursor to the specified address
     *
     * @param $cellAddress
     *
     * @return $this
     */
    public function moveTo($cellAddress): Area
    {
        if (is_string($cellAddress) && $this->_validateAddressRange($cellAddress, $numAddress)) {
            $this->sheet->setValue($cellAddress, null, null);
            $this->currentColNum = $numAddress['col'];
            $this->currentRowNum = $numAddress['row'];
        }

        return $this;
    }

    /**
     * @param $cellAddress
     *
     * @return $this
     */
    public function cell($cellAddress): Area
    {
        return $this->moveTo($cellAddress);
    }

    /**
     * Write value to the cursor position and move the cursor to the next cell in the row
     *
     * @return $this
     */
    public function nextCell(): Area
    {
        $this->currentColNum++;

        return $this;
    }

    /**
     * Move the cursor to the next cell in the row
     *
     * @return $this
     */
    public function nextRow(): Area
    {
        $this->currentRowNum++;
        $this->currentColNum = $this->dimension['colNum1'];

        return $this;
    }

    /**
     * Write a value to the cursor position and move the cursor to the next cell in the row
     *
     * @return $this
     * @phpstan-param CellValue $value
     */
    public function writeCell($value): Area
    {
        $this->setValue(['col' => $this->currentColNum, 'row' => $this->currentRowNum], $value);
        ++$this->currentColNum;

        return $this;
    }

    /**
     * Write a row data to the current row and move the cursor to the next row
     *
     * @param array $row
     *
     * @return $this
     * @phpstan-param RowValues $row
     */
    public function writeRow(array $row): Area
    {
        if ($row) {
            $end = ['row' => $this->currentRowNum, 'col' => $this->currentColNum + count($row) - 1];
            $this->_validateAddressRange($end);
        }
        foreach ($row as $cell) {
            $this->writeCell($cell);
        }
        $this->nextRow();

        return $this;
    }

    /**
     * @param string $name
     * @param array $arguments
     *
     * @return $this
     *
     * @throws \Exception
     */
    public function __call(string $name, array $arguments)
    {
        if (strpos($name, 'apply') === 0 && method_exists($this->sheet, $name)) {
            call_user_func_array([$this->sheet, $name], $arguments);

            return $this;
        }

        $trace = debug_backtrace();
        $error = 'Uncaught Error: Call to undefined method ' . __CLASS__ . '::' . $name
            . ' (called in ' . $trace[0]['file'] . ' on line ' . $trace[0]['line'] . ')';
        throw new \Exception($error);
    }
}

// EOF
