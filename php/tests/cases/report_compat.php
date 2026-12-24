<?php

declare(strict_types=1);

use EasyExcel\Compat\IOFactory;
use EasyExcel\Compat\RichText\ITextElement;
use EasyExcel\Compat\RichText\RichText;
use EasyExcel\Compat\RichText\TextElement;
use EasyExcel\Compat\Spreadsheet;
use EasyExcel\Compat\Worksheet\Drawing;
use EasyExcel\Compat\Writer\Html;
use EasyExcel\Compat\Writer\Xlsx;

/*
 * API that a report application built on PhpSpreadsheet calls: custom
 * writers, cell and comment inspection, template images, width units.
 */

final class RegisteredHtmlWriter extends Html
{
    public function workbook(): Spreadsheet
    {
        return $this->spreadsheet;
    }
}

$loaded = static function (): Spreadsheet {
    $native = new Spreadsheet();
    $s = Spreadsheet::fromHandle($native->getHandle());
    (new ReflectionProperty(Spreadsheet::class, 'connected'))->setValue($native, false);

    return $s;
};

return [
    'report: a registered writer replaces the built-in one and a new type is added' => function (): void {
        $s = new Spreadsheet();
        $before = (new ReflectionProperty(IOFactory::class, 'writers'))->getValue();
        try {
            IOFactory::registerWriter('Html', RegisteredHtmlWriter::class);
            IOFactory::registerWriter('Pdf', RegisteredHtmlWriter::class);
            T::ok(IOFactory::createWriter($s, 'Html') instanceof RegisteredHtmlWriter, 'replaced');
            $pdf = IOFactory::createWriter($s, 'Pdf');
            T::ok($pdf instanceof RegisteredHtmlWriter, 'added');
            T::ok($pdf->workbook() === $s, 'a subclass reaches the workbook, as upstream');
            T::throws(\EasyExcel\Compat\Writer\Exception::class, static fn () => IOFactory::registerWriter('X', stdClass::class));
        } finally {
            (new ReflectionProperty(IOFactory::class, 'writers'))->setValue(null, $before);
        }
    },

    'report: cell column, row, value string' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $cell = $ws->setCellValue('AB12', 'x')->getCell('AB12');
        T::same('AB', $cell->getColumn());
        T::same(12, $cell->getRow());
        T::same('x', $cell->getValueString());
        T::same('', $ws->getCell('C3')->getValueString(), 'an empty cell');
    },

    'report: a rich text run is a TextElement' => function (): void {
        $rich = new RichText();
        $run = $rich->createTextRun('a');
        T::ok($run instanceof TextElement && $run instanceof ITextElement, 'run type');
        $rich->addText(new TextElement('b'));
        T::same('ab', $rich->getPlainText());
        T::same([['text' => 'a'], ['text' => 'b']], $rich->toRunSpecs());
        T::same(null, (new TextElement('b'))->getFont());
    },

    'report: a styled cell counts for the highest row and column' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $ws->fromArray([['a', 'b'], ['c', 'd']]);
        $ws->getStyle('A1:A3')->getNumberFormat()->setFormatCode('0.00');
        T::same(3, $ws->getHighestRow());
        T::same(3, $ws->getHighestRow('A'));
        T::same(2, $ws->getHighestRow('B'), 'only the styled column');
        $ws->getStyle('D1')->getFont()->setBold(true);
        T::same('D', $ws->getHighestColumn());
        $ws->getStyle('F')->getFont()->setBold(true);
        T::same('D', $ws->getHighestColumn(), 'a full-column style creates no cells');
        $ws->insertNewRowBefore(2, 4);
        T::same(7, $ws->getHighestRow('A'), 'follows inserted rows');
        $ws->removeRow(6, 2);
        T::same(5, $ws->getHighestRow('A'), 'follows removed rows');
    },

    'report: cellExists and existing-only iteration' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $ws->setCellValue('B1', 'x');
        $ws->getStyle('D1')->getFont()->setBold(true);
        T::same([false, true, false, true], \array_map($ws->cellExists(...), ['A1', 'B1', 'C1', 'D1']));
        $it = $ws->getRowIterator(1)->current()->getCellIterator();
        T::same(false, $it->getIterateOnlyExistingCells());
        $it->setIterateOnlyExistingCells(true);
        T::same(['B', 'D'], \array_keys(\iterator_to_array($it)));
    },

    'report: a cell style can be fetched by index and copied' => function (): void {
        $s = new Spreadsheet();
        $ws = $s->getActiveSheet();
        $ws->getStyle('A1')->getFont()->setBold(true);
        $index = $ws->getCell('A1')->getXfIndex();
        T::same($index, $ws->getCell('A1')->getXfIndex(), 'stable');
        $style = clone $ws->getParentOrThrow()->getCellXfByIndex($index);
        $ws->duplicateStyle($style, 'B1:C1');
        T::same([1, 'Worksheet', 'B1:C1', ['font' => ['bold' => true]]], EasyExcelFake::calls('apply_style')[1][1]);
        T::same([], $s->getCellXfByIndex(0)->describe(), 'index 0 is the default style');
        T::throws(\EasyExcel\Compat\Exception::class, static fn () => $s->getCellXfByIndex(99));
    },

    'report: comments are listed, kept and removed' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $ws->getComment('B2')->getText()->createTextRun('one');
        $ws->getComment('b2')->getText()->createTextRun(' two');
        T::same(['B2'], \array_keys($ws->getComments()));
        T::same('one two', $ws->getComments()['B2']->getText()->getPlainText());
        T::same('one two', EasyExcelFake::calls('set_comment')[1][1][4]);
        T::same(1, \count(EasyExcelFake::calls('get_comments')), 'read from the extension once');
        $ws->removeComment('B2');
        T::same([], $ws->getComments());
        T::same([1, 'Worksheet', 'B2'], EasyExcelFake::calls('remove_comment')[0][1]);
    },

    'report: comments of a loaded file are read, and follow row edits' => function () use ($loaded): void {
        $s = $loaded();
        \easy_excel_set_comment($s->getHandle(), 'Worksheet', 'A1', 'QA', 'first');
        \easy_excel_set_comment($s->getHandle(), 'Worksheet', 'C5', 'QA', '{"type":"table"}');
        $ws = $s->getActiveSheet();
        $held = $ws->getComment('C5');
        T::same('{"type":"table"}', $held->getText()->getPlainText());
        T::same('QA', $held->getAuthor());
        T::same(2, \count(EasyExcelFake::calls('set_comment')), 'reading sends nothing back');
        $ws->insertNewRowBefore(3, 2);
        T::same(['A1', 'C7'], \array_keys($ws->getComments()));
        $held->getText()->createTextRun('!');
        T::same('C7', EasyExcelFake::calls('set_comment')[2][1][2], 'a held comment writes to its new cell');
        $ws->removeColumn('C');
        T::same(['A1'], \array_keys($ws->getComments()));
    },

    'report: a drawing changed after it was attached is sent again at save' => function (): void {
        $png = \tempnam(\sys_get_temp_dir(), 'rc');
        \file_put_contents($png, 'img');
        $s = new Spreadsheet();
        $ws = $s->getActiveSheet();
        $d = (new Drawing())->setPath($png)->setCoordinates('B2')->setCoordinates2('D5')->setDescription('{"a":1}');
        $d->setWorksheet($ws);
        T::same('D5', $d->getCoordinates2());
        T::same('{"a":1}', EasyExcelFake::calls('add_image')[0][1][3]['description']);
        (new Xlsx($s))->save('php://memory');
        T::same(1, \count(EasyExcelFake::calls('add_image')), 'unchanged: not sent again');
        $d->setResizeProportional(false)->setWidth(80)->setOffsetX(7);
        (new Xlsx($s))->save('php://memory');
        T::same([1, 'Worksheet', 'B2'], EasyExcelFake::calls('remove_images')[0][1]);
        T::same(80, EasyExcelFake::calls('add_image')[1][1][3]['width']);
        \unlink($png);
    },

    'report: images of a loaded file can be read and replaced' => function () use ($loaded): void {
        $s = $loaded();
        EasyExcelFake::$loadedImages[$s->getHandle()]['Worksheet'] = [
            ['cell' => 'C3', 'name' => 'Logo', 'description' => '{"type":"logo"}', 'extension' => '.png',
                'data' => \base64_encode('original'), 'width' => 80, 'height' => 40, 'offsetX' => 3, 'offsetY' => 4],
            ['cell' => 'C3', 'name' => 'Twin', 'description' => '', 'extension' => '.png',
                'data' => \base64_encode('twin'), 'width' => 8, 'height' => 4, 'offsetX' => 0, 'offsetY' => 0],
        ];
        $ws = $s->getActiveSheet();
        [$logo, $twin] = $ws->getDrawingCollection();
        T::same(['C3', 'Logo', '{"type":"logo"}', 80, 40, 3, 4], [$logo->getCoordinates(), $logo->getName(),
            $logo->getDescription(), $logo->getWidth(), $logo->getHeight(), $logo->getOffsetX(), $logo->getOffsetY()]);
        T::same('original', \file_get_contents($logo->getPath()));
        T::ok(\basename($logo->getPath()) !== \basename($twin->getPath()), 'distinct file names');

        // a copy of the same picture elsewhere is not a change
        $copy = \tempnam(\sys_get_temp_dir(), 'rc');
        \copy($logo->getPath(), $copy);
        $logo->setPath($copy);
        (new Xlsx($s))->save('php://memory');
        T::same([], EasyExcelFake::calls('add_image'), 'left as it is in the file');

        $ws->insertNewRowBefore(1);
        T::same('C4', $logo->getCoordinates(), 'follows inserted rows');
        \file_put_contents($copy, 'replacement');
        $logo->setPath($copy);
        (new Xlsx($s))->save('php://memory');
        T::same([[1, 'Worksheet', 'C4']], \array_column(EasyExcelFake::calls('remove_images'), 1));
        T::same(['Logo', 'Twin'], \array_map(static fn (array $c): string => $c[1][3]['name'], EasyExcelFake::calls('add_image')),
            'the other picture on that cell is put back');
        $tmp = $twin->getPath();
        $s->disconnectWorksheets();
        T::ok(!\is_file($tmp), 'extracted files are cleaned up');
        \unlink($copy);
    },

    'report: column width and row height accept units' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $col = $ws->getColumnDimension('A')->setWidth(100, 'px');
        T::same(14.2822, $col->getWidth(), 'as PhpSpreadsheet converts it');
        T::same(14.2822, EasyExcelFake::calls('set_col_width')[0][1][4]);
        T::same(100.0, $col->getWidth('px'));
        T::same(20.0, $ws->getColumnDimension('B')->setWidth(20)->getWidth());
        $row = $ws->getRowDimension(1)->setRowHeight(20, 'px');
        T::same(15.0, $row->getRowHeight());
        T::same(20.0, $row->getRowHeight('px'));
        T::same(-1.0, $ws->getColumnDimension('C')->getWidth('px'), 'unset stays unset');
        T::throws(\EasyExcel\Compat\Exception::class, static fn () => $col->getWidth('furlong'));
    },

    'report: auto-size can be switched off, and survives a width' => function (): void {
        $dim = (new Spreadsheet())->getActiveSheet()->getColumnDimension('B');
        $dim->setAutoSize(true)->setWidth(15);
        T::same(2, \count(EasyExcelFake::calls('set_col_autosize')), 'upstream auto-size wins over a width');
        $dim->setAutoSize(false);
        T::same([1, 'Worksheet', 2, 2], EasyExcelFake::calls('clear_col_autosize')[0][1]);
        $dim->setWidth(15);
        T::same(2, \count(EasyExcelFake::calls('set_col_autosize')));
    },

    'report: alignment read-back covers indent, rotation and shrink' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $ws->getStyle('A1')->getAlignment()->setIndent(2)->setTextRotation(45)->setShrinkToFit(true);
        $read = $ws->getStyle('A1')->getAlignment();
        T::same([2, 45, true], [$read->getIndent(), $read->getTextRotation(), $read->getShrinkToFit()]);
    },

    'report: conditional styles are found by cell and listed by range' => function (): void {
        T::same(31, \EasyExcel\Compat\Worksheet\Worksheet::SHEET_TITLE_MAXIMUM_LENGTH);
        $ws = (new Spreadsheet())->getActiveSheet();
        T::same([], $ws->getConditionalStylesCollection());
        T::same(null, $ws->getConditionalRange('A1'));
        $rule = (new \EasyExcel\Compat\Style\Conditional())->setConditionType('expression')->setConditions('$A2>1');
        $ws->getStyle('A2:C9')->setConditionalStyles([$rule]);
        T::same(['A2:C9'], \array_keys($ws->getConditionalStylesCollection()));
        T::same('A2:C9', $ws->getConditionalRange('b5'));
        T::same(null, $ws->getConditionalRange('D5'));
        T::same([$rule], $ws->getConditionalStyles('B5'));
        T::same([$rule], $ws->getStyle('B5')->getConditionalStyles(), 'a cell inside the range has the rule');
        T::same([], $ws->getConditionalStyles('D5'));
        $ws->getStyle('A2:C9')->setConditionalStyles([]);
        T::same([], $ws->getConditionalStylesCollection(), 'cleared');
    },

    'report: a registered reader is used, and anything else is refused' => function (): void {
        $readers = new ReflectionProperty(IOFactory::class, 'readers');
        $before = $readers->getValue();
        try {
            IOFactory::registerReader('Tsv', \EasyExcel\Compat\Reader\Csv::class);
            T::ok(IOFactory::createReader('Tsv') instanceof \EasyExcel\Compat\Reader\Csv, 'added');
            T::throws(\EasyExcel\Compat\Reader\Exception::class, static fn () => IOFactory::registerReader('X', stdClass::class));
        } finally {
            $readers->setValue(null, $before);
        }
    },

    'report: a text element can be changed, and hashes by its text' => function (): void {
        $e = new TextElement('a');
        $before = $e->getHashCode();
        T::same('b', $e->setText('b')->getText());
        T::ok($e->getHashCode() !== $before, 'other text, other hash');
        T::same($before, $e->setText('a')->getHashCode(), 'same text, same hash');
    },

    'report: a dimension keeps bare numbers and converts units' => function (): void {
        $of = static fn (string $s): array => [
            (new \EasyExcel\Compat\Helper\Dimension($s))->width(),
            (new \EasyExcel\Compat\Helper\Dimension($s))->height(),
        ];
        T::same([12.0, 12.0], $of('12'), 'no unit');
        T::same([13.7109, 72.0], $of('96px'), 'absolute');
        T::same([2.3419, 2.3419], $of('2em'), 'relative units are column-width units');
    },

    'report: a cell iterator steps back over missing cells' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $ws->fromArray([['a', null, 'c']]);
        $it = $ws->getRowIterator(1)->current()->getCellIterator();
        $it->setIterateOnlyExistingCells(true);
        $it->next();
        T::same('C', $it->key());
        $it->prev();
        T::same('A', $it->key(), 'B is skipped');
        $it->prev();
        T::ok(!$it->valid(), 'before the first cell');
    },

    'report: styles and drawings follow inserted and removed columns' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $ws->getStyle('B1')->getFont()->setBold(true);
        $ws->getStyle('D3')->getFont()->setBold(true);
        $d = (new Drawing())->setPath('missing.png', false)->setCoordinates('B2')->setCoordinates2('D5');
        T::ok($d->getResizeProportional(), 'on by default');
        $d->setWorksheet($ws);
        T::ok(!$d->isChanged(), 'a picture without a readable file compares by its path');
        T::same('D', $ws->getHighestColumn(2), 'B is not styled down to row 2');
        $ws->insertNewColumnBeforeByIndex(1, 2);
        T::same('F', $ws->getHighestColumn());
        T::same(['D2', 'F5'], [$d->getCoordinates(), $d->getCoordinates2()]);
        $ws->removeColumn('F');
        T::same('D', $ws->getHighestColumn(), 'a removed column takes its style along');
        T::same(['D2', 'F5'], [$d->getCoordinates(), $d->getCoordinates2()], 'a corner in a removed column stays');
    },

    'report: a comment is addressable by an index pair' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $ws->getComment([2, 3])->getText()->createTextRun('x');
        T::same(['B3'], \array_keys($ws->getComments()));
    },

    'report: malformed coordinates and ranges match no conditional style' => function (): void {
        $ws = (new Spreadsheet())->getActiveSheet();
        $find = (new ReflectionMethod($ws, 'rangeContaining'))->invoke(...);
        T::same(null, $find($ws, 'A1:B2', ['A1:C9' => []]), 'a range is not a cell');
        T::same('A:A B2:C3', $find($ws, 'B2', ['A:A B2:C3' => []]), 'an unbounded part is passed over');
    },

    'report: an unusable temporary directory is reported' => function (): void {
        $make = new ReflectionMethod(\EasyExcel\Compat\Worksheet\Worksheet::class, 'makeImageDir');
        T::throws(\EasyExcel\Compat\Exception::class, static fn () => $make->invoke(null, __DIR__ . '/no-such-directory'));
    },

    'report: a PDF driver subclass loads without its library installed' => function (): void {
        $code = '\putenv("EASY_EXCEL_ALIAS=off");'
            . '\spl_autoload_register(static function (string $c): void { $f = ' . \var_export(__DIR__ . '/../../src/', true)
            . ' . \strtr($c, "\\\\", "/") . ".php"; if (\is_file($f)) { require $f; } });'
            . 'class P extends EasyExcel\Compat\Writer\Pdf\Mpdf { protected function createExternalWriterInstance(array $config): \Mpdf\Mpdf { throw new Exception; } }'
            . 'echo "loaded";';
        T::same('loaded', \trim((string) \shell_exec('XDEBUG_MODE=off ' . \escapeshellarg(PHP_BINARY) . ' -r ' . \escapeshellarg($code) . ' 2>&1')));
    },
];
