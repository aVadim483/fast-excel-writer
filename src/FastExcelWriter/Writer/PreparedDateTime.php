<?php

namespace avadim\FastExcelWriter\Writer;

/** @internal A date conversion shared by width measurement and one cell write. */
final class PreparedDateTime
{
    /** @var mixed */
    public $sourceValue;
    /** @var float|int|false */
    public $serial;
    public string $timezone;
    public bool $dateWithLocale;

    public function __construct($value, bool $dateWithLocale = false)
    {
        $this->sourceValue = $value instanceof \DateTime ? clone $value : $value;
        $this->timezone = date_default_timezone_get();
        $this->dateWithLocale = $dateWithLocale;
        $this->serial = self::convert($value, $dateWithLocale);
    }

    /** @return float|int|false */
    public static function convert($value, bool $dateWithLocale)
    {
        if ($dateWithLocale && is_numeric($value)) {
            return $value + 0;
        }

        return Writer::convertDateTime($value instanceof \DateTimeInterface ? $value->getTimestamp() : $value);
    }
}
