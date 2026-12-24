<?php

declare(strict_types=1);

namespace EasyExcel\Compat\Helper;

use EasyExcel\Compat\Exception;

/**
 * A size with an optional CSS unit, converted the way PhpSpreadsheet does:
 * to column width units (width) or points (height), assuming Calibri 11.
 */
class Dimension
{
    public const UOM_CENTIMETERS = 'cm';
    public const UOM_MILLIMETERS = 'mm';
    public const UOM_INCHES = 'in';
    public const UOM_PIXELS = 'px';
    public const UOM_POINTS = 'pt';
    public const UOM_PICA = 'pc';

    /** Pixels per unit, at 96 dpi. */
    public const ABSOLUTE_UNITS = [
        self::UOM_CENTIMETERS => 96.0 / 2.54,
        self::UOM_MILLIMETERS => 96.0 / 25.4,
        self::UOM_INCHES => 96.0,
        self::UOM_PIXELS => 1.0,
        self::UOM_POINTS => 96.0 / 72,
        self::UOM_PICA => 96.0 * 12 / 72,
    ];

    /** Column width units per unit. */
    public const RELATIVE_UNITS = [
        'em' => 10.0 / 8.54,
        'ex' => 10.0 / 8.54,
        'ch' => 10.0 / 8.54,
        'rem' => 10.0 / 8.54,
        'vw' => 8.54,
        'vh' => 8.54,
        'vmin' => 8.54,
        'vmax' => 8.54,
        '%' => 8.54 / 100,
    ];

    /** Column width units per pixel for Calibri 11. */
    private const WIDTH_PER_PIXEL = 9.140625 / 64;

    protected float|int $size;

    protected ?string $unit = null;

    public function __construct(string $dimension)
    {
        $parts = \sscanf($dimension, '%[1234567890.]%s');
        $size = (float) ($parts[0] ?? 0.0);
        $unit = \strtolower($parts[1] ?? '');
        if (isset(self::ABSOLUTE_UNITS[$unit])) {
            $size *= self::ABSOLUTE_UNITS[$unit];
            $this->unit = self::UOM_PIXELS;
        } elseif (isset(self::RELATIVE_UNITS[$unit])) {
            $size = \round($size * self::RELATIVE_UNITS[$unit], 4);
        }
        $this->size = $size;
    }

    public function width(): float
    {
        return $this->unit === null ? (float) $this->size : \round((int) $this->size * self::WIDTH_PER_PIXEL, 4);
    }

    public function height(): float
    {
        return $this->unit === null ? (float) $this->size : $this->toUnit(self::UOM_POINTS);
    }

    public function toUnit(string $unitOfMeasure): float
    {
        $unitOfMeasure = \strtolower($unitOfMeasure);
        if (!isset(self::ABSOLUTE_UNITS[$unitOfMeasure])) {
            throw new Exception("$unitOfMeasure is not a valid unit of measure");
        }
        $pixels = $this->unit === null ? \round($this->size / self::WIDTH_PER_PIXEL) : $this->size;

        return $pixels / self::ABSOLUTE_UNITS[$unitOfMeasure];
    }
}
