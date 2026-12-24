<?php

declare(strict_types=1);

namespace EasyExcel\Compat\Worksheet;

use EasyExcel\Compat\Cell\Coordinate;
use EasyExcel\Compat\Helper\Dimension;
use EasyExcel\Native;

/**
 * Column width / auto-size facade for one column, or — with a null column
 * index, as handed out by Worksheet::getDefaultColumnDimension() — for the
 * sheet-wide default width (sheetFormatPr; free in streaming mode).
 */
class ColumnDimension
{
    private float $width = -1;
    private bool $autoSize = false;

    public function __construct(private Worksheet $worksheet, private ?string $columnIndex)
    {
    }

    public function getColumnIndex(): ?string
    {
        return $this->columnIndex;
    }

    public function setWidth(float|int $width, ?string $unitOfMeasure = null): static
    {
        if ($unitOfMeasure !== null && $width >= 0) {
            $width = (new Dimension($width . $unitOfMeasure))->width();
        }
        $this->width = (float) $width;
        if (null === $this->columnIndex) {
            Native::setDefaultColWidth(
                $this->worksheet->getParent()->getHandle(),
                $this->worksheet->getTitle(),
                (float) $width,
            );

            return $this;
        }
        $col = Coordinate::columnIndexFromString($this->columnIndex);
        Native::setColWidth(
            $this->worksheet->getParent()->getHandle(),
            $this->worksheet->getTitle(),
            $col,
            $col,
            (float) $width,
        );
        if ($this->autoSize) {
            // the extension lets the last call win; upstream measures an
            // auto-size column at save whatever width it was given
            $this->setAutoSize(true);
        }

        return $this;
    }

    public function getWidth(?string $unitOfMeasure = null): float
    {
        return $unitOfMeasure === null || $this->width < 0
            ? $this->width
            : (new Dimension((string) $this->width))->toUnit($unitOfMeasure);
    }

    /** Auto width is approximated at save time by character count (COMPAT.md). */
    public function setAutoSize(bool $autoSize): static
    {
        $wasOn = $this->autoSize;
        $this->autoSize = $autoSize;
        if (!$autoSize && $wasOn && null !== $this->columnIndex) {
            $col = Coordinate::columnIndexFromString($this->columnIndex);
            Native::clearColAutoSize(
                $this->worksheet->getParent()->getHandle(),
                $this->worksheet->getTitle(),
                $col,
                $col,
            );
        }
        // Auto-size on the default dimension is state-only, like
        // PhpSpreadsheet (its Xlsx writer only reads the default width).
        if ($autoSize && null !== $this->columnIndex) {
            $col = Coordinate::columnIndexFromString($this->columnIndex);
            Native::setColAutoSize(
                $this->worksheet->getParent()->getHandle(),
                $this->worksheet->getTitle(),
                $col,
                $col,
            );
        }

        return $this;
    }

    public function getAutoSize(): bool
    {
        return $this->autoSize;
    }
}
