<?php

declare(strict_types=1);

namespace EasyExcel\Compat\Worksheet;

use EasyExcel\Compat\Helper\Dimension;
use EasyExcel\Native;

/**
 * Row height facade for one row, or — with a null row index, as handed out
 * by Worksheet::getDefaultRowDimension() — for the sheet-wide default
 * (sheetFormatPr; free in streaming mode, unlike per-row heights).
 */
class RowDimension
{
    private float $height = -1;

    public function __construct(private Worksheet $worksheet, private ?int $rowIndex)
    {
    }

    public function getRowIndex(): ?int
    {
        return $this->rowIndex;
    }

    public function setRowHeight(float|int $height, ?string $unitOfMeasure = null): static
    {
        if ($unitOfMeasure !== null && $height >= 0) {
            $height = (new Dimension($height . $unitOfMeasure))->height();
        }
        $this->height = (float) $height;
        if (null === $this->rowIndex) {
            Native::setDefaultRowHeight(
                $this->worksheet->getParent()->getHandle(),
                $this->worksheet->getTitle(),
                (float) $height,
            );
        } else {
            Native::setRowHeight(
                $this->worksheet->getParent()->getHandle(),
                $this->worksheet->getTitle(),
                $this->rowIndex,
                (float) $height,
            );
        }

        return $this;
    }

    public function getRowHeight(?string $unitOfMeasure = null): float
    {
        return $unitOfMeasure === null || $this->height < 0
            ? $this->height
            : (new Dimension($this->height . Dimension::UOM_POINTS))->toUnit($unitOfMeasure);
    }
}
