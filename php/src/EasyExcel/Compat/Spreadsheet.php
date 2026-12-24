<?php

declare(strict_types=1);

namespace EasyExcel\Compat;

use EasyExcel\Compat\Cell\IValueBinder;
use EasyExcel\Compat\Worksheet\Worksheet;
use EasyExcel\Native;

/**
 * PhpSpreadsheet-compatible workbook holding only an int64 extension handle;
 * all data lives in Go. Destruction (or disconnectWorksheets(), the
 * PhpSpreadsheet idiom) releases the native workbook; the extension's idle
 * TTL is the backstop (PLAN.md §7.6).
 */
class Spreadsheet
{
    private int $handle;

    /** @var list<Worksheet> in workbook order */
    private array $worksheets = [];

    private bool $connected = true;

    public function __construct()
    {
        $this->handle = Native::newWorkbook();
        $this->worksheets[] = new Worksheet($this, 'Worksheet');
    }

    /** @internal wrap an already-open native workbook (IOFactory::load) */
    public static function fromHandle(int $handle): static
    {
        /** @var static $s */
        $s = (new \ReflectionClass(static::class))->newInstanceWithoutConstructor();
        $s->handle = $handle;
        $s->connected = true;
        $s->loaded = true;
        foreach (Native::sheets($handle) as $name) {
            $s->worksheets[] = new Worksheet($s, $name);
        }

        return $s;
    }

    private bool $loaded = false;

    /** @internal whether the workbook came from a file */
    public function isLoaded(): bool
    {
        return $this->loaded;
    }

    /** @internal */
    public function getHandle(): int
    {
        if (!$this->connected) {
            throw new Exception('Spreadsheet has been disconnected');
        }

        return $this->handle;
    }

    public function getActiveSheet(): Worksheet
    {
        [$pos] = Native::activeSheet($this->getHandle());

        return $this->worksheets[$pos] ?? $this->worksheets[0];
    }

    public function getActiveSheetIndex(): int
    {
        [$pos] = Native::activeSheet($this->getHandle());

        return $pos;
    }

    public function setActiveSheetIndex(int $index): Worksheet
    {
        Native::setActiveSheet($this->getHandle(), $index);

        return $this->worksheets[$index];
    }

    public function setActiveSheetIndexByName(string $worksheetName): Worksheet
    {
        foreach ($this->worksheets as $i => $ws) {
            if ($ws->getTitle() === $worksheetName) {
                return $this->setActiveSheetIndex($i);
            }
        }

        throw new Exception("Workbook does not contain sheet: $worksheetName");
    }

    /**
     * PhpSpreadsheet parity: attach an externally constructed (detached)
     * Worksheet. The sheet is created natively under its current title and
     * inserted at $sheetIndex (appended when null/out of range).
     */
    public function addSheet(Worksheet $worksheet, ?int $sheetIndex = null): Worksheet
    {
        if ($this->getSheetByName($worksheet->getTitle()) !== null) {
            throw new Exception(
                'Workbook already contains a worksheet named "' . $worksheet->getTitle() . '"; rename it first'
            );
        }
        $worksheet->rebindParent($this);
        Native::addSheet($this->getHandle(), $worksheet->getTitle());
        if ($sheetIndex === null || $sheetIndex >= \count($this->worksheets)) {
            $this->worksheets[] = $worksheet;
        } else {
            Native::moveSheet($this->getHandle(), $worksheet->getTitle(), $sheetIndex);
            \array_splice($this->worksheets, $sheetIndex, 0, [$worksheet]);
        }

        return $worksheet;
    }

    public function createSheet(?int $sheetIndex = null): Worksheet
    {
        $name = $this->nextSheetName();
        Native::addSheet($this->getHandle(), $name);
        $ws = new Worksheet($this, $name);
        if ($sheetIndex === null || $sheetIndex >= \count($this->worksheets)) {
            $this->worksheets[] = $ws;
        } else {
            Native::moveSheet($this->getHandle(), $name, $sheetIndex);
            \array_splice($this->worksheets, $sheetIndex, 0, [$ws]);
        }

        return $ws;
    }

    /**
     * easy-excel extra: duplicates a sheet (values, styles, structure) under
     * a new name, appended at the end. PhpSpreadsheet's clone idiom is not
     * supported (COMPAT.md).
     */
    public function copySheet(string $sourceTitle, string $newTitle): Worksheet
    {
        Native::copySheet($this->getHandle(), $sourceTitle, $newTitle);
        $ws = new Worksheet($this, $newTitle);
        $this->worksheets[] = $ws;

        return $ws;
    }

    public function getSheet(int $index): Worksheet
    {
        return $this->worksheets[$index]
            ?? throw new Exception("Your requested sheet index: $index is out of bounds.");
    }

    public function getSheetByName(string $name): ?Worksheet
    {
        foreach ($this->worksheets as $ws) {
            if ($ws->getTitle() === $name) {
                return $ws;
            }
        }

        return null;
    }

    public function getSheetCount(): int
    {
        return \count($this->worksheets);
    }

    /** @return list<string> */
    public function getSheetNames(): array
    {
        return \array_map(static fn (Worksheet $ws): string => $ws->getTitle(), $this->worksheets);
    }

    /** @return list<Worksheet> */
    public function getAllSheets(): array
    {
        return $this->worksheets;
    }

    public function getIndex(Worksheet $worksheet): int
    {
        foreach ($this->worksheets as $i => $ws) {
            if ($ws === $worksheet) {
                return $i;
            }
        }

        throw new Exception('Sheet does not exist.');
    }

    public function removeSheetByIndex(int $sheetIndex): void
    {
        $ws = $this->getSheet($sheetIndex);
        $ws->flush();
        Native::deleteSheet($this->getHandle(), $ws->getTitle());
        $ws->discardExtractedImages();
        \array_splice($this->worksheets, $sheetIndex, 1);
    }

    /** Workbook-level value binder (PhpSpreadsheet >= 2.x); overrides the legacy static Cell binder. */
    private ?IValueBinder $valueBinder = null;

    public function setValueBinder(?IValueBinder $valueBinder): static
    {
        $this->valueBinder = $valueBinder;

        return $this;
    }

    public function getValueBinder(): ?IValueBinder
    {
        return $this->valueBinder;
    }

    private ?Document\Properties $properties = null;

    public function getProperties(): Document\Properties
    {
        return $this->properties ??= new Document\Properties($this);
    }

    private ?Style\Style $defaultStyle = null;

    /** Workbook default style, layered under everything and applied to untouched cells. */
    public function getDefaultStyle(): Style\Style
    {
        return $this->defaultStyle ??= Style\Style::defaultFor($this);
    }

    /** @return array<string, NamedRange> keyed by upper-cased name, PhpSpreadsheet shape */
    public function getDefinedNames(): array
    {
        $out = [];
        foreach (Native::getDefinedNames($this->getHandle()) as $dn) {
            $out[\strtoupper($dn['name'])] = new NamedRange(
                $dn['name'],
                $dn['scope'] !== '' ? $this->getSheetByName($dn['scope']) : null,
                $dn['refersTo'],
                $dn['scope'] !== '',
            );
        }

        return $out;
    }

    /** @var list<array<string, mixed>> cell styles handed out by index; 0 is the default */
    private array $cellXfs = [[]];

    /** @internal @param array<string, mixed> $spec */
    public function registerCellXf(array $spec): int
    {
        $index = \array_search($spec, $this->cellXfs, true);
        if ($index === false) {
            $this->cellXfs[] = $spec;
            $index = \count($this->cellXfs) - 1;
        }

        return (int) $index;
    }

    /** A style by the index Cell::getXfIndex() returned. */
    public function getCellXfByIndex(int $cellStyleIndex): Style\Style
    {
        if (!isset($this->cellXfs[$cellStyleIndex])) {
            throw new Exception("There is no cell style with index $cellStyleIndex");
        }

        return Style\Style::fromSpec($this->cellXfs[$cellStyleIndex]);
    }

    private ?Reader\IReadFilter $readFilter = null;

    /** @internal set by Reader\Xlsx; consulted by Worksheet reads */
    public function setReadFilter(?Reader\IReadFilter $filter): void
    {
        $this->readFilter = $filter;
    }

    /** @internal */
    public function getReadFilter(): ?Reader\IReadFilter
    {
        return $this->readFilter;
    }

    public function addNamedRange(NamedRange $namedRange): bool
    {
        Native::definedName(
            $this->getHandle(),
            $namedRange->getName(),
            $namedRange->getRefersTo(),
            $namedRange->getLocalOnly() ? ($namedRange->getWorksheet()?->getTitle() ?? '') : '',
        );

        return true;
    }

    public function addDefinedName(NamedRange $definedName): bool
    {
        return $this->addNamedRange($definedName);
    }

    /** @internal flush every sheet's write-behind buffer */
    public function flushAll(): void
    {
        foreach ($this->worksheets as $ws) {
            $ws->flush();
        }
    }

    /** Releases the native workbook, like PhpSpreadsheet's memory-free idiom. */
    public function disconnectWorksheets(): void
    {
        if ($this->connected) {
            $this->connected = false;
            foreach ($this->worksheets as $ws) {
                $ws->discardExtractedImages();
            }
            Native::close($this->handle);
        }
    }

    public function garbageCollect(): static
    {
        return $this;
    }

    public function __destruct()
    {
        $this->disconnectWorksheets();
    }

    private function nextSheetName(): string
    {
        $names = $this->getSheetNames();
        $i = \count($names);
        do {
            $name = 'Worksheet' . $i;
            ++$i;
        } while (\in_array($name, $names, true));

        return $name;
    }
}
