<?php

declare(strict_types=1);

namespace EasyExcel\Compat\Worksheet\PivotTable;

/**
 * One value of a pivot table, PhpSpreadsheet 5.13 style: a source column and
 * how it is aggregated. A table has one PivotField per source column but any
 * number of data fields, so a column can be both summed and averaged.
 */
class PivotDataField
{
    /**
     * @param int     $fieldIndex zero-based position in the pivot cache's field list
     * @param ?string $subtotal   one of the PivotField::SUBTOTAL_* constants
     */
    public function __construct(
        private readonly int $fieldIndex,
        private string $name = '',
        private ?string $subtotal = null,
        private ?string $caption = null,
    ) {
    }

    public function getFieldIndex(): int
    {
        return $this->fieldIndex;
    }

    public function getName(): string
    {
        return $this->name;
    }

    public function setName(string $name): self
    {
        $this->name = $name;

        return $this;
    }

    public function getSubtotal(): ?string
    {
        return $this->subtotal;
    }

    public function setSubtotal(?string $subtotal): self
    {
        $this->subtotal = $subtotal;

        return $this;
    }

    public function getCaption(): ?string
    {
        return $this->caption;
    }

    public function setCaption(?string $caption): self
    {
        $this->caption = $caption;

        return $this;
    }
}
