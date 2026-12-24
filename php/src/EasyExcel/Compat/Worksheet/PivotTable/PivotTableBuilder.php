<?php

declare(strict_types=1);

namespace EasyExcel\Compat\Worksheet\PivotTable;

use EasyExcel\Compat\Cell\Coordinate;
use EasyExcel\Compat\Exception;
use EasyExcel\Compat\Shared\StringHelper;
use EasyExcel\Compat\Worksheet\Worksheet;

/**
 * Builds a new pivot table from a source range, PhpSpreadsheet 5.10 style:
 * field names come from the range's header row, fields are placed on the
 * row / column / page / value axes, and build() registers the table on the
 * target sheet. Writer\Xlsx writes it through excelize.AddPivotTable with
 * refresh-on-load set, so the values are computed when the file opens.
 *
 * The source range is read in bulk (rangeToArray, 1k rows per extension call)
 * rather than cell by cell.
 */
class PivotTableBuilder
{
    private readonly string $sourceRange;

    /**
     * The header row as displayed (formatted text), which is the name
     * excelize gives each field.
     *
     * @var list<string> in source-column order
     */
    private readonly array $fieldNames;

    /**
     * Raw header values whose displayed text differs, e.g. the number 2024
     * shown as "2,024": callers may name a field either way.
     *
     * @var array<string, string> raw value => field name
     */
    private readonly array $fieldAliases;

    /** @var array<string, string> field name => its one row / column / page axis */
    private array $axes = [];

    /** @var list<array{field: string, subtotal: string, caption: string}> in request order; a field may repeat */
    private array $values = [];

    /** @var array<string, PivotFieldGroup> */
    private array $groups = [];

    /** @param string $sourceRange the source range including its header row, e.g. "A1:C100" */
    public function __construct(private readonly Worksheet $sourceWorksheet, string $sourceRange)
    {
        $this->sourceRange = \str_replace('$', '', $sourceRange);
        [$this->fieldNames, $this->fieldAliases] = $this->readHeaderNames();
    }

    public function addRowField(string $fieldName): self
    {
        return $this->place($fieldName, PivotField::AXIS_ROW);
    }

    public function addColumnField(string $fieldName): self
    {
        return $this->place($fieldName, PivotField::AXIS_COLUMN);
    }

    /** Places a field on the report-filter axis. */
    public function addPageField(string $fieldName): self
    {
        return $this->place($fieldName, PivotField::AXIS_PAGE);
    }

    /** Stored on the cache definition but not written (COMPAT.md divergence 33). */
    public function groupFieldByNumericRange(string $fieldName, float $interval, ?float $startNum = null, ?float $endNum = null): self
    {
        $fieldName = $this->resolveField($fieldName);
        $this->groups[$fieldName] = PivotFieldGroup::numeric($interval, $startNum, $endNum);

        return $this;
    }

    /**
     * Stored on the cache definition but not written (COMPAT.md divergence 33).
     *
     * @param string|array<string> $groupBy one or more PivotFieldGroup::GROUP_BY_* constants
     */
    public function groupFieldByDate(string $fieldName, array|string $groupBy, ?string $startDate = null, ?string $endDate = null): self
    {
        $fieldName = $this->resolveField($fieldName);
        $this->groups[$fieldName] = PivotFieldGroup::date($groupBy, $startDate, $endDate);

        return $this;
    }

    /**
     * Adds a value. A field may be added more than once with different
     * aggregations, and may also sit on an axis.
     *
     * @param string $subtotal one of the PivotField::SUBTOTAL_* constants
     */
    public function addDataField(string $fieldName, string $subtotal = PivotField::SUBTOTAL_SUM, ?string $caption = null): self
    {
        $fieldName = $this->resolveField($fieldName);
        $this->values[] = [
            'field' => $fieldName,
            'subtotal' => $subtotal,
            'caption' => $caption ?? self::defaultCaption($subtotal, $fieldName),
        ];

        return $this;
    }

    /** @param string $targetCell top-left cell of the pivot table, e.g. "A3" */
    public function build(Worksheet $targetWorksheet, string $targetCell, string $name = 'PivotTable1'): PivotTable
    {
        $this->assertHasDataField();
        $this->assertHeadersNamed();

        $cache = (new PivotCacheDefinition(1))
            ->setSourceWorksheet($this->sourceWorksheet->getTitle())
            ->setSourceRange($this->sourceRange)
            ->setCacheFields($this->fieldNames);
        foreach ($this->distinctValues() as $fieldName => $values) {
            // a numeric header ("2024") comes back as an int array key
            $fieldName = (string) $fieldName;
            $cache->setSharedItems($fieldName, $values);
            if (isset($this->groups[$fieldName])) {
                $cache->setFieldGroup($fieldName, $this->groups[$fieldName]);
            }
        }

        $targetCell = \str_replace('$', '', $targetCell);
        $pivotTable = (new PivotTable($name))
            ->setGenerated(true)
            ->setCacheDefinition($cache)
            // the extent is recomputed on refresh; a one-cell ref is the start
            ->setLocation("$targetCell:$targetCell");

        foreach ($this->fieldNames as $index => $fieldName) {
            $pivotTable->addField(
                (new PivotField($index, $fieldName))->setAxis($this->axes[$fieldName] ?? PivotField::AXIS_NONE),
            );
        }
        foreach ($this->values as ['field' => $fieldName, 'subtotal' => $subtotal, 'caption' => $caption]) {
            $index = (int) \array_search($fieldName, $this->fieldNames, true);
            $pivotTable->getFields()[$index]->addAggregation($subtotal, $caption);
            $pivotTable->addDataFieldDefinition(new PivotDataField($index, $fieldName, $subtotal, $caption));
        }
        $targetWorksheet->addPivotTable($pivotTable);

        return $pivotTable;
    }

    /** A field sits on at most one axis, so a later placement replaces an earlier one. */
    private function place(string $fieldName, string $axis): self
    {
        $this->axes[$this->resolveField($fieldName)] = $axis;

        return $this;
    }

    /** The field a caller means by $fieldName: its displayed header, or the raw value behind one. */
    private function resolveField(string $fieldName): string
    {
        if (\in_array($fieldName, $this->fieldNames, true)) {
            return $fieldName;
        }
        if (isset($this->fieldAliases[$fieldName])) {
            return $this->fieldAliases[$fieldName];
        }

        throw new Exception("Pivot source field '{$fieldName}' does not exist in range {$this->sourceRange}");
    }

    /**
     * Every source column needs a header excelize can read at save. A formula
     * header has no text until the workbook is calculated, so it reads empty.
     */
    private function assertHeadersNamed(): void
    {
        $empty = \array_search('', $this->fieldNames, true);
        if ($empty !== false) {
            [[$startCol, $headerRow]] = Coordinate::rangeBoundaries($this->sourceRange);
            $cell = Coordinate::stringFromColumnIndex($startCol + $empty) . $headerRow;

            throw new Exception("Pivot source range {$this->sourceRange} has no header text in {$cell}; a header must be a value, not an uncalculated formula");
        }
    }

    private function assertHasDataField(): void
    {
        if ($this->values === []) {
            throw new Exception('A pivot table requires at least one data (value) field');
        }
    }

    /** @return array{list<string>, array<string, string>} field names and raw-value aliases */
    private function readHeaderNames(): array
    {
        [[$startCol, $headerRow], [$endCol]] = Coordinate::rangeBoundaries($this->sourceRange);
        $toString = static fn (mixed $v): string => StringHelper::convertToString($v, false);

        // formatted text: it is what excelize resolves field names against,
        // and a raw read would turn a text header like "007" into 7
        $names = \array_map($toString, $this->readRows($startCol, $headerRow, $endCol, $headerRow, true)[0] ?? []);
        $aliases = [];
        foreach (\array_map($toString, $this->readRows($startCol, $headerRow, $endCol, $headerRow)[0] ?? []) as $i => $raw) {
            $name = $names[$i] ?? '';
            // a displayed header always wins over another column's raw value
            if ($name !== '' && $raw !== $name && !\in_array($raw, $names, true) && !isset($aliases[$raw])) {
                $aliases[$raw] = $name;
            }
        }

        return [$names, $aliases];
    }

    /** @return array<string, list<string>> distinct non-empty values per field, first-seen order */
    private function distinctValues(): array
    {
        [[$startCol, $headerRow], [$endCol, $lastRow]] = Coordinate::rangeBoundaries($this->sourceRange);
        $seen = \array_fill_keys($this->fieldNames, []);
        if ($lastRow > $headerRow) {
            foreach ($this->readRows($startCol, $headerRow + 1, $endCol, $lastRow) as $row) {
                foreach ($this->fieldNames as $i => $fieldName) {
                    $value = StringHelper::convertToString($row[$i] ?? null, false);
                    if ($value !== '') {
                        $seen[$fieldName][$value] = true;
                    }
                }
            }
        }

        return \array_map(static fn (array $values): array => \array_map('strval', \array_keys($values)), $seen);
    }

    /** @return list<list<mixed>> raw values (formulas as source, like Cell::getValue()), or displayed text when $formatted */
    private function readRows(int $startCol, int $startRow, int $endCol, int $endRow, bool $formatted = false): array
    {
        $range = Coordinate::stringFromColumnIndex($startCol) . $startRow
            . ':' . Coordinate::stringFromColumnIndex($endCol) . $endRow;

        return \array_map(
            'array_values',
            \array_values($this->sourceWorksheet->rangeToArray($range, null, false, $formatted)),
        );
    }

    private static function defaultCaption(string $subtotal, string $fieldName): string
    {
        $label = match ($subtotal) {
            PivotField::SUBTOTAL_COUNT, PivotField::SUBTOTAL_COUNT_NUMS => 'Count',
            PivotField::SUBTOTAL_AVERAGE => 'Average',
            PivotField::SUBTOTAL_MAX => 'Max',
            PivotField::SUBTOTAL_MIN => 'Min',
            PivotField::SUBTOTAL_PRODUCT => 'Product',
            PivotField::SUBTOTAL_STD_DEV => 'StdDev',
            PivotField::SUBTOTAL_STD_DEV_P => 'StdDevp',
            PivotField::SUBTOTAL_VAR => 'Var',
            PivotField::SUBTOTAL_VAR_P => 'Varp',
            default => 'Sum',
        };

        return "{$label} of {$fieldName}";
    }
}
