<?php

declare(strict_types=1);

use EasyExcel\Compat\Worksheet\PivotTable\PivotCacheDefinition;
use EasyExcel\Compat\Worksheet\PivotTable\PivotDataField;
use EasyExcel\Compat\Worksheet\PivotTable\PivotField;
use EasyExcel\Compat\Exception;
use EasyExcel\Compat\Reader\Xlsx\PivotTableReader;
use EasyExcel\Compat\Spreadsheet;
use EasyExcel\Compat\Worksheet\PivotTable\PivotFieldGroup;
use EasyExcel\Compat\Worksheet\PivotTable\PivotTable;
use EasyExcel\Compat\Worksheet\PivotTable\PivotTableBuilder;
use EasyExcel\Compat\Writer\Xlsx;

/** A Data sheet with a header row and four sales rows, plus an empty Report sheet. */
function pivotSalesWorkbook(): Spreadsheet
{
    $s = new Spreadsheet();
    $data = $s->getActiveSheet()->setTitle('Data');
    $data->fromArray([
        ['Region', 'Product', 'Amount'],
        ['East', 'Pens', 10],
        ['West', 'Pens', 20],
        ['East', 'Ink', 5],
        ['', 'Ink', 7],
    ]);
    $s->createSheet()->setTitle('Report');

    return $s;
}

function pivotSave(Spreadsheet $s): void
{
    $path = \tempnam(\sys_get_temp_dir(), 'pivot') . '.xlsx';
    try {
        (new Xlsx($s))->save($path);
    } finally {
        @\unlink($path);
    }
}

/** @return list<array{int, string, ?string, ?string}> index, name, subtotal and caption of each data field */
function pivotDataFieldRows(PivotTable $t): array
{
    return \array_map(
        static fn (PivotDataField $f): array => [$f->getFieldIndex(), $f->getName(), $f->getSubtotal(), $f->getCaption()],
        $t->getDataFieldDefinitions(),
    );
}

/** Pivot parts as excelize writes them: Region on rows, Product on columns, Amount averaged and summed. */
function pivotPartsFixture(): array
{
    $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';

    return [
        'table' => "<pivotTableDefinition $main name=\"Sales\" cacheId=\"2\"><location ref=\"A3:D9\" firstHeaderRow=\"1\"/>"
            . '<pivotFields count="3"><pivotField axis="axisRow"/><pivotField axis="axisCol"/><pivotField dataField="1"/></pivotFields>'
            . '<rowFields count="1"><field x="0"/></rowFields>'
            . '<dataFields count="2"><dataField name="Average of Amount" fld="2" subtotal="average"/><dataField name="x" fld="9"/></dataFields>'
            . '</pivotTableDefinition>',
        'cache' => "<pivotCacheDefinition $main refreshOnLoad=\"true\"><cacheSource type=\"worksheet\">"
            . '<worksheetSource ref="A1:C4" sheet="Data"/></cacheSource>'
            . '<cacheFields count="3"><cacheField name="Region"/><cacheField name="Product"/><cacheField name="Amount"/></cacheFields>'
            . '</pivotCacheDefinition>',
    ];
}

function pivotXml(string $xml): \SimpleXMLElement
{
    return \simplexml_load_string($xml, \SimpleXMLElement::class, 0, 'http://schemas.openxmlformats.org/spreadsheetml/2006/main');
}

return [
    // -------------------------------------------------------- PivotFieldGroup

    'pivot: PivotFieldGroup::numeric carries the bucket range' => function (): void {
        $g = PivotFieldGroup::numeric(100.0, 0.0, 1000.0);
        T::same(PivotFieldGroup::TYPE_NUMERIC, $g->getType());
        T::ok($g->isNumeric() && !$g->isDate(), 'numeric');
        T::same(100.0, $g->getInterval());
        T::same(0.0, $g->getStartNum(), 'an explicit 0 is not unset');
        T::same(1000.0, $g->getEndNum());
        T::same([], $g->getGroupBy());
    },

    'pivot: PivotFieldGroup::date normalises groupBy to a list' => function (): void {
        $one = PivotFieldGroup::date(PivotFieldGroup::GROUP_BY_MONTHS);
        T::same(['months'], $one->getGroupBy());
        T::same(null, $one->getStartDate());
        T::same(1.0, $one->getInterval(), 'interval keeps its default');

        $many = PivotFieldGroup::date(
            [3 => PivotFieldGroup::GROUP_BY_YEARS, 7 => PivotFieldGroup::GROUP_BY_QUARTERS],
            '2026-01-01',
            '2026-12-31',
        );
        T::ok($many->isDate() && !$many->isNumeric(), 'date');
        T::same(['years', 'quarters'], $many->getGroupBy(), 'reindexed');
        T::same('2026-01-01', $many->getStartDate());
        T::same('2026-12-31', $many->getEndDate());
    },

    'pivot: PivotFieldGroup GROUP_BY_* match rangePr@groupBy' => function (): void {
        T::same(
            ['seconds', 'minutes', 'hours', 'days', 'months', 'quarters', 'years'],
            [
                PivotFieldGroup::GROUP_BY_SECONDS, PivotFieldGroup::GROUP_BY_MINUTES,
                PivotFieldGroup::GROUP_BY_HOURS, PivotFieldGroup::GROUP_BY_DAYS,
                PivotFieldGroup::GROUP_BY_MONTHS, PivotFieldGroup::GROUP_BY_QUARTERS,
                PivotFieldGroup::GROUP_BY_YEARS,
            ],
        );
    },

    'pivot: PivotFieldGroup has no public constructor' => function (): void {
        T::ok(!(new \ReflectionMethod(PivotFieldGroup::class, '__construct'))->isPublic(), 'factories only');
    },

    // ------------------------------------------------------------- PivotField

    'pivot: PivotField starts unplaced and not a value field' => function (): void {
        $f = new PivotField(2, 'Region');
        T::same(2, $f->getIndex());
        T::same('Region', $f->getName());
        T::same(PivotField::AXIS_NONE, $f->getAxis());
        T::same(false, $f->isDataField());
        T::same(null, $f->getSubtotal());
        T::same(null, $f->getDataFieldCaption());
        T::same('', (new PivotField(0))->getName(), 'name defaults to empty');
    },

    'pivot: PivotField setters round-trip and are fluent' => function (): void {
        $f = new PivotField(1);
        $same = $f->setName('Amount')->setAxis(PivotField::AXIS_VALUES)->setDataField(true)
            ->setSubtotal(PivotField::SUBTOTAL_AVERAGE)->setDataFieldCaption('Average of Amount');
        T::ok($same === $f, 'fluent');
        T::same('Amount', $f->getName());
        T::same('axisValues', $f->getAxis());
        T::same(true, $f->isDataField());
        T::same('average', $f->getSubtotal());
        T::same('Average of Amount', $f->getDataFieldCaption());
        $f->setSubtotal(null)->setDataFieldCaption(null);
        T::same(null, $f->getSubtotal());
    },

    'pivot: PivotField constants match the OOXML attribute values' => function (): void {
        T::same(['axisRow', 'axisCol', 'axisPage'], [PivotField::AXIS_ROW, PivotField::AXIS_COLUMN, PivotField::AXIS_PAGE]);
        T::same(
            ['sum', 'count', 'average', 'max', 'min', 'product', 'countNums', 'stdDev', 'stdDevp', 'var', 'varp'],
            [
                PivotField::SUBTOTAL_SUM, PivotField::SUBTOTAL_COUNT, PivotField::SUBTOTAL_AVERAGE,
                PivotField::SUBTOTAL_MAX, PivotField::SUBTOTAL_MIN, PivotField::SUBTOTAL_PRODUCT,
                PivotField::SUBTOTAL_COUNT_NUMS, PivotField::SUBTOTAL_STD_DEV, PivotField::SUBTOTAL_STD_DEV_P,
                PivotField::SUBTOTAL_VAR, PivotField::SUBTOTAL_VAR_P,
            ],
        );
    },

    // --------------------------------------------------- PivotCacheDefinition

    'pivot: PivotCacheDefinition starts empty' => function (): void {
        $c = new PivotCacheDefinition();
        T::same(null, $c->getCacheId());
        T::same(null, $c->getSourceWorksheet());
        T::same(null, $c->getSourceRange());
        T::same([], $c->getCacheFields());
        T::same(null, $c->getCacheFieldName(0));
        T::same([], $c->getSharedItems('Region'), 'unknown field has no items');
        T::same(null, $c->getFieldGroup('Region'));
        T::same(4, (new PivotCacheDefinition(4))->getCacheId());
    },

    'pivot: PivotCacheDefinition source and fields round-trip' => function (): void {
        $c = (new PivotCacheDefinition())->setCacheId(1)->setSourceWorksheet('Data')->setSourceRange('A1:C9')
            ->addCacheField('Region')->addCacheField('Month');
        T::same(1, $c->getCacheId());
        T::same('Data', $c->getSourceWorksheet());
        T::same('A1:C9', $c->getSourceRange());
        T::same(['Region', 'Month'], $c->getCacheFields());
        T::same('Month', $c->getCacheFieldName(1), 'index is declaration order');

        $c->setCacheFields([2 => 'A', 9 => 'B']);
        T::same(['A', 'B'], $c->getCacheFields(), 'reindexed');
        $c->setSourceRange(null)->setCacheId(null);
        T::same(null, $c->getSourceRange());
    },

    'pivot: PivotCacheDefinition shared items and groups are per field' => function (): void {
        $group = PivotFieldGroup::numeric(10.0);
        $c = (new PivotCacheDefinition())
            ->setSharedItems('Region', [4 => 'East', 8 => 'West'])
            ->setFieldGroup('Amount', $group);
        T::same(['East', 'West'], $c->getSharedItems('Region'), 'reindexed');
        T::same([], $c->getSharedItems('Amount'));
        T::ok($c->getFieldGroup('Amount') === $group, 'same group instance');
        T::same(null, $c->getFieldGroup('Region'));
    },

    // ------------------------------------------------------------- PivotTable

    'pivot: PivotTable defaults' => function (): void {
        $t = new PivotTable('Sales');
        T::same('Sales', $t->getName());
        T::same('Sales', (string) $t);
        T::same(false, $t->isGenerated());
        T::same(null, $t->getWorksheet());
        T::same('', $t->getLocation());
        T::same(null, $t->getCacheDefinition());
        T::same([], $t->getFields());
        T::same('', (new PivotTable())->getName());
    },

    'pivot: PivotTable splits fields by axis, in order' => function (): void {
        $t = (new PivotTable('P'))
            ->addField((new PivotField(0, 'Region'))->setAxis(PivotField::AXIS_ROW))
            ->addField((new PivotField(1, 'Product'))->setAxis(PivotField::AXIS_COLUMN))
            ->addField((new PivotField(2, 'Year'))->setAxis(PivotField::AXIS_PAGE))
            ->addField((new PivotField(3, 'Amount'))->setDataField(true)->setSubtotal('sum'))
            ->addField((new PivotField(4, 'Month'))->setAxis(PivotField::AXIS_ROW))
            ->addField(new PivotField(5, 'Unused'));
        $names = static fn (array $fields): array => \array_map(static fn (PivotField $f): string => $f->getName(), $fields);
        T::same(['Region', 'Month'], $names($t->getRowFields()));
        T::same(['Product'], $names($t->getColumnFields()));
        T::same(['Year'], $names($t->getPageFields()));
        T::same(['Amount'], $names($t->getDataFields()));
        T::same(6, \count($t->getFields()));
        T::same([0], \array_keys($t->getColumnFields()), 'axis lists are reindexed');
    },

    'pivot: PivotTable setters round-trip' => function (): void {
        $cache = new PivotCacheDefinition(1);
        $t = (new PivotTable())->setName('Q')->setGenerated(true)->setLocation('A3:A3')->setCacheDefinition($cache);
        T::same('Q', $t->getName());
        T::same(true, $t->isGenerated());
        T::same('A3:A3', $t->getLocation());
        T::ok($t->getCacheDefinition() === $cache, 'same cache');
    },

    'pivot: Worksheet pivot table collection' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        T::same(0, \count($ws->getPivotTableCollection()));
        $a = new PivotTable('Sales');
        T::ok($ws->addPivotTable($a) === $ws, 'fluent');
        $ws->addPivotTable(new PivotTable('Costs'));
        T::ok($a->getWorksheet() === $ws, 'addPivotTable binds the worksheet');
        T::ok($ws->getPivotTables() === $ws->getPivotTableCollection(), 'alias returns the same collection');
        T::same(['Sales', 'Costs'], $ws->getPivotTableNames());
        T::ok($ws->getPivotTableByName('sALES') === $a, 'lookup is case-insensitive');
        T::same(null, $ws->getPivotTableByName('Nope'));
        $ws->removePivotTableCollection();
        T::same([], $ws->getPivotTableNames());
    },

    // ------------------------------------------------------ PivotTableBuilder

    'pivot: builder reads field names from the header row' => function (): void {
        $s = pivotSalesWorkbook();
        $b = new PivotTableBuilder($s->getSheetByName('Data'), '$A$1:$C$5');
        $t = $b->addRowField('Region')->addDataField('Amount')->build($s->getSheetByName('Report'), '$B$3');
        T::same(['Region', 'Product', 'Amount'], $t->getCacheDefinition()->getCacheFields());
        T::same('A1:C5', $t->getCacheDefinition()->getSourceRange(), '$ markers stripped');
        T::same('Data', $t->getCacheDefinition()->getSourceWorksheet());
        T::same(1, $t->getCacheDefinition()->getCacheId());
        T::same('B3:B3', $t->getLocation(), 'degenerate one-cell location, like upstream');
        T::same('PivotTable1', $t->getName(), 'default name');
        T::ok($t->isGenerated(), 'built tables are generated');
    },

    'pivot: builder places fields and derives captions' => function (): void {
        $s = pivotSalesWorkbook();
        $t = (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))
            ->addRowField('Region')
            ->addColumnField('Product')
            ->addDataField('Amount', PivotField::SUBTOTAL_COUNT_NUMS)
            ->build($s->getSheetByName('Report'), 'A3', 'Sales');
        T::same('Sales', $t->getName());
        T::same('Region', $t->getRowFields()[0]->getName());
        T::same('Product', $t->getColumnFields()[0]->getName());
        $amount = $t->getDataFields()[0];
        T::same(2, $amount->getIndex(), 'fields keep source-column order');
        T::same('countNums', $amount->getSubtotal());
        T::same('Count of Amount', $amount->getDataFieldCaption(), 'countNums is captioned Count, like upstream');
        T::same(PivotField::AXIS_NONE, $amount->getAxis(), 'value fields carry no axis');
        T::same(3, \count($t->getFields()));

        $custom = (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))
            ->addDataField('Amount', PivotField::SUBTOTAL_MAX, 'Biggest')
            ->build($s->getSheetByName('Report'), 'H3', 'Max');
        T::same('Biggest', $custom->getDataFields()[0]->getDataFieldCaption());
    },

    'pivot: builder records distinct values and groups on the cache' => function (): void {
        $s = pivotSalesWorkbook();
        $t = (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))
            ->addRowField('Region')
            ->groupFieldByNumericRange('Amount', 10.0, 0.0)
            ->addDataField('Amount')
            ->build($s->getSheetByName('Report'), 'A3');
        $cache = $t->getCacheDefinition();
        T::same(['East', 'West'], $cache->getSharedItems('Region'), 'first-seen order, blanks skipped');
        T::same(['10', '20', '5', '7'], $cache->getSharedItems('Amount'), 'values are strings');
        T::same(10.0, $cache->getFieldGroup('Amount')->getInterval());
        T::same(null, $cache->getFieldGroup('Region'));
    },

    'pivot: PivotDataField carries its constructor values and setters round-trip' => function (): void {
        $f = new PivotDataField(2, 'Amount', PivotField::SUBTOTAL_SUM, 'Total');
        T::same([2, 'Amount', 'sum', 'Total'], [$f->getFieldIndex(), $f->getName(), $f->getSubtotal(), $f->getCaption()]);
        T::ok($f->setName('Net')->setSubtotal(PivotField::SUBTOTAL_MAX)->setCaption(null) === $f, 'fluent');
        T::same(['Net', 'max', null], [$f->getName(), $f->getSubtotal(), $f->getCaption()]);
        $bare = new PivotDataField(0);
        T::same(['', null, null], [$bare->getName(), $bare->getSubtotal(), $bare->getCaption()]);
    },

    'pivot: data field definitions derive from the fields until one is added' => function (): void {
        $t = (new PivotTable('P'))
            ->addField(new PivotField(0, 'Region'))
            ->addField((new PivotField(1, 'Amount'))->setDataField(true)->setSubtotal('max')->setDataFieldCaption('Top'));
        T::same([[1, 'Amount', 'max', 'Top']], pivotDataFieldRows($t));
        T::ok($t->addDataFieldDefinition(new PivotDataField(1, 'Amount', 'min', 'Low')) === $t, 'fluent');
        T::same([[1, 'Amount', 'min', 'Low']], pivotDataFieldRows($t), 'an explicit list replaces the derived one');
    },

    'pivot: builder keeps every aggregation of one column, in request order' => function (): void {
        $s = pivotSalesWorkbook();
        $t = (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))
            ->addRowField('Region')
            ->addDataField('Amount', PivotField::SUBTOTAL_SUM)
            ->addDataField('Product', PivotField::SUBTOTAL_COUNT)
            ->addDataField('Amount', PivotField::SUBTOTAL_AVERAGE, 'Mean')
            ->build($s->getSheetByName('Report'), 'A3', 'Sales');
        T::same([
            [2, 'Amount', 'sum', 'Sum of Amount'],
            [1, 'Product', 'count', 'Count of Product'],
            [2, 'Amount', 'average', 'Mean'],
        ], pivotDataFieldRows($t));
        T::same(3, \count($t->getFields()), 'still one field per source column');
        T::same(2, \count($t->getDataFields()));
        T::same('sum', $t->getFields()[2]->getSubtotal(), 'the field itself carries the first aggregation');

        pivotSave($s);
        T::same([
            ['field' => 'Amount', 'subtotal' => 'sum', 'caption' => 'Sum of Amount'],
            ['field' => 'Product', 'subtotal' => 'count', 'caption' => 'Count of Product'],
            ['field' => 'Amount', 'subtotal' => 'average', 'caption' => 'Mean'],
        ], EasyExcelFake::calls('set_pivot_tables')[0][1][2][0]['data'], 'all of them reach the extension');
    },

    'pivot: a column can sit on an axis and be a value, in either order' => function (): void {
        $s = pivotSalesWorkbook();
        $builder = static fn (): PivotTableBuilder => new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5');
        $report = $s->getSheetByName('Report');
        foreach ([
            'axis first' => $builder()->addRowField('Region')->addDataField('Region', PivotField::SUBTOTAL_COUNT),
            'value first' => $builder()->addDataField('Region', PivotField::SUBTOTAL_COUNT)->addRowField('Region'),
        ] as $order => $b) {
            $t = $b->build($report, 'A3', $order);
            T::same('Region', ($t->getRowFields()[0] ?? null)?->getName(), "$order: row kept");
            T::same([[0, 'Region', 'count', 'Count of Region']], pivotDataFieldRows($t), "$order: value kept");
        }
    },

    'pivot: a second axis placement replaces the first' => function (): void {
        $s = pivotSalesWorkbook();
        $t = (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))
            ->addRowField('Region')->addColumnField('Region')->addDataField('Amount')
            ->build($s->getSheetByName('Report'), 'A3');
        T::same([], $t->getRowFields());
        T::same('Region', $t->getColumnFields()[0]->getName());
    },

    'pivot: a data field is written by its index, whatever its name' => function (): void {
        $s = pivotSalesWorkbook();
        (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))->addDataField('Amount')
            ->build($s->getSheetByName('Report'), 'A3')
            ->addDataFieldDefinition(new PivotDataField(2, '', PivotField::SUBTOTAL_MIN, 'Low'));
        pivotSave($s);
        $data = EasyExcelFake::calls('set_pivot_tables')[0][1][2][0]['data'];
        T::same(['field' => 'Amount', 'subtotal' => 'min', 'caption' => 'Low'], $data[1]);
    },

    'pivot: builder registers the table on the target sheet' => function (): void {
        $s = pivotSalesWorkbook();
        $report = $s->getSheetByName('Report');
        $t = (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))->addDataField('Amount')->build($report, 'A3');
        T::ok($report->getPivotTableByName('PivotTable1') === $t, 'registered');
        T::ok($t->getWorksheet() === $report, 'bound to the target');
        T::same([], $s->getSheetByName('Data')->getPivotTableNames(), 'not on the source sheet');
    },

    'pivot: builder rejects unknown fields and a missing data field' => function (): void {
        $s = pivotSalesWorkbook();
        $b = new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5');
        T::throws(Exception::class, fn () => $b->addRowField('Nope'), 'unknown row field');
        T::throws(Exception::class, fn () => $b->groupFieldByDate('Nope', PivotFieldGroup::GROUP_BY_YEARS), 'unknown group field');
        $b->addRowField('Region');
        T::throws(Exception::class, fn () => $b->build($s->getSheetByName('Report'), 'A3'), 'no data field');
    },

    'pivot: builder accepts numeric header names' => function (): void {
        $s = new Spreadsheet();
        $data = $s->getActiveSheet()->setTitle('Data');
        $data->fromArray([['Region', 2023, 2024], ['East', 10, 12]]);
        $t = (new PivotTableBuilder($data, 'A1:C2'))->addRowField('Region')->addDataField('2024')
            ->build($s->createSheet(), 'A3');
        T::same(['Region', '2023', '2024'], $t->getCacheDefinition()->getCacheFields());
        T::same(['12'], $t->getCacheDefinition()->getSharedItems('2024'), 'year columns keep their items');
    },

    'pivot: builder reads header names as formatted text' => function (): void {
        $s = pivotSalesWorkbook();
        new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5');
        $reads = \array_slice(EasyExcelFake::calls('read_rows'), -2);
        T::same(false, $reads[0][1][4], 'names: not the raw read, which coerces "007" to 7');
        T::same(true, $reads[1][1][4], 'then the raw values, for aliases');
    },

    'pivot: a header is addressable by its raw value as well as its displayed text' => function (): void {
        $s = new Spreadsheet();
        $data = $s->getActiveSheet()->setTitle('Data');
        $data->fromArray([['Region', 2024], ['East', 12]]);
        EasyExcelFake::$displayText = ['2024' => '2,024'];
        $b = new PivotTableBuilder($data, 'A1:B2');
        EasyExcelFake::$displayText = [];
        $t = $b->addRowField('Region')->addDataField('2024')->build($s->createSheet(), 'A3');
        T::same(['Region', '2,024'], $t->getCacheDefinition()->getCacheFields(), 'named as excelize will read it');
        T::same('Sum of 2,024', $t->getFields()[1]->getDataFieldCaption());
        $b->addDataField('2,024');
        T::throws(Exception::class, fn () => $b->addDataField('2.024'), 'neither form');
    },

    'pivot: an empty header fails the build, not the save' => function (): void {
        $s = new Spreadsheet();
        $data = $s->getActiveSheet()->setTitle('Data');
        $data->fromArray([['Region', '=A1', 'Amount'], ['East', 'x', 12]]);
        EasyExcelFake::$displayText = ['=A1' => '']; // an uncalculated formula has no text
        $b = (new PivotTableBuilder($data, 'A1:C2'))->addDataField('Amount');
        EasyExcelFake::$displayText = [];
        try {
            $b->build($s->createSheet(), 'A3');
            T::ok(false, 'expected an exception');
        } catch (Exception $e) {
            T::ok(\str_contains($e->getMessage(), 'B1'), 'names the cell: ' . $e->getMessage());
        }
    },

    'pivot: a failed write still counts as written, so clearing reaches the extension' => function (): void {
        $s = pivotSalesWorkbook();
        $report = $s->getSheetByName('Report');
        $report->addPivotTable((new PivotTable('Bad'))->setGenerated(true)->setLocation('A3')->setCacheDefinition(
            (new PivotCacheDefinition(1))->setSourceWorksheet('Data')->setSourceRange('A1:C5'),
        ));
        EasyExcelFake::$failPivotTables = true;
        T::throws(\Throwable::class, fn () => pivotSave($s));
        EasyExcelFake::$failPivotTables = false;
        $report->removePivotTableCollection();
        pivotSave($s);
        $calls = EasyExcelFake::calls('set_pivot_tables');
        T::same([], \end($calls)[1][2], 'the partly written set is cleared');
    },

    // ------------------------------------------------- writing generated pivots

    'pivot: nothing is sent until save, then the spec reaches the extension' => function (): void {
        $s = pivotSalesWorkbook();
        (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))
            ->addRowField('Region')->addColumnField('Product')->addPageField('Amount')
            ->addDataField('Amount', PivotField::SUBTOTAL_AVERAGE)
            ->build($s->getSheetByName('Report'), 'A3', 'Sales');
        T::same([], EasyExcelFake::calls('set_pivot_tables'), 'build alone sends nothing');

        pivotSave($s);
        $calls = EasyExcelFake::calls('set_pivot_tables');
        T::same(1, \count($calls), 'only the sheet with pivots is synced');
        T::same('Report', $calls[0][1][1]);
        T::same([[
            'name' => 'Sales',
            'sourceSheet' => 'Data',
            'sourceRange' => 'A1:C5',
            'location' => 'A3:A3',
            'rows' => [['field' => 'Region']],
            'columns' => [['field' => 'Product']],
            'filters' => [['field' => 'Amount']],
            'data' => [['field' => 'Amount', 'subtotal' => 'average', 'caption' => 'Average of Amount']],
        ]], $calls[0][1][2], 'Amount is a page field and a value at once, like upstream 5.13');
    },

    'pivot: every save resends the full set, and clearing it sends an empty list' => function (): void {
        $s = pivotSalesWorkbook();
        $report = $s->getSheetByName('Report');
        (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))->addDataField('Amount')->build($report, 'A3', 'A');
        pivotSave($s);
        $report->getPivotTableByName('A')->setName('Renamed');
        pivotSave($s);
        $report->removePivotTableCollection();
        pivotSave($s);
        pivotSave($s);

        $calls = EasyExcelFake::calls('set_pivot_tables');
        T::same(3, \count($calls), 'two saves with tables, one clearing call, then nothing');
        T::same('Renamed', $calls[1][1][2][0]['name'], 'later edits reach the next save');
        T::same([], $calls[2][1][2], 'clearing replaces the written set with nothing');
    },

    'pivot: loaded (non-generated) tables are not sent' => function (): void {
        $s = pivotSalesWorkbook();
        $s->getSheetByName('Report')->addPivotTable(new PivotTable('FromFile'));
        pivotSave($s);
        T::same([], EasyExcelFake::calls('set_pivot_tables'));
    },

    'pivot: a generated table without a cache definition fails the save' => function (): void {
        $s = pivotSalesWorkbook();
        $s->getSheetByName('Report')->addPivotTable((new PivotTable('Broken'))->setGenerated(true));
        T::throws(Exception::class, fn () => pivotSave($s));
    },

    // --------------------------------------------- Reader\Xlsx\PivotTableReader

    'pivot: reader parses name, location, source and field layout' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $parts = pivotPartsFixture();
        (new PivotTableReader($ws, pivotXml($parts['table']), pivotXml($parts['cache'])))->load();

        $t = $ws->getPivotTableByName('Sales');
        T::ok($t !== null, 'registered on the sheet');
        T::same('A3:D9', $t->getLocation());
        T::ok(!$t->isGenerated(), 'loaded tables are not generated');
        $cache = $t->getCacheDefinition();
        T::same(2, $cache->getCacheId());
        T::same('Data', $cache->getSourceWorksheet());
        T::same('A1:C4', $cache->getSourceRange());
        T::same(['Region', 'Product', 'Amount'], $cache->getCacheFields());
        T::same('Region', $t->getRowFields()[0]->getName());
        T::same('Product', $t->getColumnFields()[0]->getName());
        $amount = $t->getDataFields();
        T::same(1, \count($amount), 'a dataField pointing at a missing field is ignored');
        T::same('Amount', $amount[0]->getName());
        T::same('average', $amount[0]->getSubtotal());
        T::same('Average of Amount', $amount[0]->getDataFieldCaption());
    },

    'pivot: reader keeps every aggregation of one column' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
        (new PivotTableReader($ws, pivotXml("<pivotTableDefinition $main name=\"Two\">"
            . '<pivotFields><pivotField dataField="1"/></pivotFields><dataFields><dataField name="Total" fld="0"/>'
            . '<dataField name="Mean" fld="0" subtotal="average"/><dataField name="No column"/></dataFields></pivotTableDefinition>')))->load();
        $t = $ws->getPivotTableByName('Two');
        T::same([[0, '', 'sum', 'Total'], [0, '', 'average', 'Mean']], pivotDataFieldRows($t), 'an entry without a column is skipped');
        T::same('sum', $t->getDataFields()[0]->getSubtotal(), 'the field itself carries the first aggregation');
        T::same('Total', $t->getDataFields()[0]->getDataFieldCaption());
    },

    'pivot: reader works without a cache definition' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"';
        (new PivotTableReader($ws, pivotXml("<pivotTableDefinition $main name=\"Bare\">"
            . '<pivotFields><pivotField/></pivotFields><dataFields><dataField fld="0"/></dataFields></pivotTableDefinition>')))->load();
        $t = $ws->getPivotTableByName('Bare');
        T::same(null, $t->getCacheDefinition()->getCacheId());
        T::same(null, $t->getCacheDefinition()->getSourceRange());
        T::same('', $t->getFields()[0]->getName(), 'no cache, no field names');
        T::same('sum', $t->getDataFields()[0]->getSubtotal(), 'sum when subtotal is absent');
        T::same('', $t->getLocation());
    },

    'pivot: a loaded sheet exposes its file tables and never resends them' => function (): void {
        $s = pivotSalesWorkbook();
        EasyExcelFake::$loadedPivots[$s->getHandle()]['Report'] = [pivotPartsFixture()];
        $report = $s->getSheetByName('Report');
        T::same(['Sales'], $report->getPivotTableNames());
        T::ok($report->getPivotTableByName('Sales')->getWorksheet() === $report, 'bound to the sheet');

        (new PivotTableBuilder($s->getSheetByName('Data'), 'A1:C5'))->addDataField('Amount')->build($report, 'H3', 'New');
        T::same(['Sales', 'New'], $report->getPivotTableNames(), 'file tables come first');
        pivotSave($s);
        $calls = EasyExcelFake::calls('set_pivot_tables');
        T::same(['New'], \array_column($calls[0][1][2], 'name'), 'only the generated table is sent');
        T::same(1, \count(\array_filter(
            EasyExcelFake::calls('loaded_pivot_tables'),
            static fn (array $c): bool => $c[1][1] === 'Report',
        )), 'the file is asked once per sheet');
    },

    'pivot: a save without touching pivots never asks the extension' => function (): void {
        pivotSave(pivotSalesWorkbook());
        T::same([], EasyExcelFake::calls('loaded_pivot_tables'));
    },
];
