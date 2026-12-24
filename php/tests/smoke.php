<?php

declare(strict_types=1);

/*
 * End-to-end smoke test against the REAL extension (not the fake ABI).
 * Run inside the built image:
 *
 *   docker run --rm -v $PWD/php:/opt/easy-excel/php frankenphp-easy-excel \
 *       frankenphp php-cli /opt/easy-excel/php/tests/smoke.php
 *
 * Exercises the full stack: alias bootstrap -> shim buffering -> CGO bridge
 * -> Go core -> excelize -> a real .xlsx on disk, then reads it back.
 */

$root = \dirname(__DIR__);
\spl_autoload_register(static function (string $class) use ($root): void {
    if (\str_starts_with($class, 'EasyExcel\\')) {
        $path = $root . '/src/EasyExcel/' . \str_replace('\\', '/', \substr($class, 10)) . '.php';
        if (\is_file($path)) {
            require $path;
        }
    }
});
require $root . '/src/bootstrap.php';

function check(bool $cond, string $what): void
{
    if (!$cond) {
        \fwrite(STDERR, "SMOKE FAIL: $what\n");
        exit(1);
    }
    echo "  ok  $what\n";
}

check(\function_exists('easy_excel_new'), 'extension is loaded (easy_excel_new exists)');
echo '  ..  extension version: ' . \easy_excel_version() . "\n";

// --- write path -------------------------------------------------------------
$s = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws = $s->getActiveSheet();
check($ws->getTitle() === 'Worksheet', 'default sheet name');

$rows = [];
for ($i = 1; $i <= 10000; ++$i) {
    $rows[] = ["customer-$i", $i, \round($i * 1.37, 2), $i % 2 === 0 ? 'paid' : 'open'];
}
$t0 = \hrtime(true);
$ws->fromArray($rows);
$ws->setCellValue('F1', '=B2+B3');
$ws->setCellValue('F2', '0042');
$ws->setCellValueExplicit('F3', '=not_formula', \PhpOffice\PhpSpreadsheet\Cell\DataType::TYPE_STRING);
$ws->setCellValue('F4', new DateTime('2026-06-11 12:00:00', new DateTimeZone('UTC')));
$ws->getStyle('F4')->getNumberFormat()->setFormatCode('yyyy-mm-dd');

$file = \sys_get_temp_dir() . '/smoke.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s, 'Xlsx')->save($file);
$ms = (int) ((\hrtime(true) - $t0) / 1e6);
check(\is_file($file) && \filesize($file) > 10000, "10k rows written + saved ({$ms}ms, " . \filesize($file) . ' bytes)');
$s->disconnectWorksheets();

// --- read path ---------------------------------------------------------------
$r = \PhpOffice\PhpSpreadsheet\IOFactory::load($file);
$rs = $r->getActiveSheet();
check($rs->getCell('A1')->getValue() === 'customer-1', 'string round-trip');
check($rs->getCell('B2')->getValue() === 2.0, 'number round-trip');
check($rs->getCell('F2')->getValue() === '0042', 'leading-zero string preserved');
check($rs->getCell('F1')->getValue() === '=B2+B3', 'formula source preserved');
$calc = $rs->getCell('F1')->getCalculatedValue();
check($calc == 5, 'formula calculated by excelize engine (got ' . \var_export($calc, true) . ')');
check($rs->getCell('F3')->getValue() === '=not_formula', 'explicit string not a formula');
check($rs->getCell('F4')->getFormattedValue() === '2026-06-11', 'date number format applied');
check($rs->getHighestRow() === 10000, 'highest row');
$sum = 0;
foreach ($rs->toArray(null, true, false) as $row) {
    $sum += \count($row);
}
check($sum >= 40000, "toArray chunked read ($sum cells)");
$r->disconnectWorksheets();
@\unlink($file);

// --- phase 2: styles & structure end-to-end --------------------------------------
$s3 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws3 = $s3->getActiveSheet();

// the report pattern: style first, then bulk-write — must stay streaming
$ws3->getStyle('A1:C1')->applyFromArray([
    'font' => ['bold' => true, 'color' => ['rgb' => 'FFFFFF']],
    'fill' => ['fillType' => 'solid', 'startColor' => ['rgb' => '4472C4']],
    'borders' => ['allBorders' => ['borderStyle' => 'thin']],
    'alignment' => ['horizontal' => 'center'],
]);
$ws3->getStyle('B2:B5000')->getNumberFormat()->setFormatCode('#,##0.00');
$ws3->getColumnDimension('A')->setWidth(28);
$ws3->getRowDimension(1)->setRowHeight(24);
// sheet-wide defaults (sheetFormatPr) set before the first streamed row —
// must ride the preamble for free, not force a degrade (real extension,
// not the fake ABI: this is what caught easy-excel#dims shipping with the
// PHP side wired to Go natives that didn't exist yet)
$ws3->getDefaultRowDimension()->setRowHeight(22);
$ws3->getDefaultColumnDimension()->setWidth(16);
$ws3->freezePane('A2');
$ws3->mergeCells('E1:F1');

$data = [['Name', 'Amount', 'Status']];
for ($i = 2; $i <= 5000; ++$i) {
    $data[] = ["item-$i", $i * 1.5, 'ok'];
}
$ws3->fromArray($data);

// save-time deferred ops (documented one-time degrade)
$ws3->setAutoFilter('A1:C5000');
$ws3->getCell('A2')->getHyperlink()->setUrl('https://example.com/item-2');
$ws3->getComment('B2')->getText()->createTextRun('reviewed');
$ws3->getColumnDimension('C')->setAutoSize(true);
$ws3->getPageSetup()->setOrientation(\PhpOffice\PhpSpreadsheet\Worksheet\PageSetup::ORIENTATION_LANDSCAPE);
$s3->addNamedRange(new \PhpOffice\PhpSpreadsheet\NamedRange('amounts', $ws3, '$B$2:$B$5000'));

$styled = \sys_get_temp_dir() . '/smoke-styled.xlsx';
$t1 = \hrtime(true);
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s3, 'Xlsx')->save($styled);
$ms = (int) ((\hrtime(true) - $t1) / 1e6);
check(\is_file($styled) && \filesize($styled) > 5000, "styled report saved ({$ms}ms, " . \filesize($styled) . ' bytes)');

$zip = new \ZipArchive();
$zip->open($styled);
$sheetXml = (string) $zip->getFromName('xl/worksheets/sheet1.xml');
$zip->close();
check(
    \str_contains($sheetXml, 'defaultRowHeight="22"') && \str_contains($sheetXml, 'defaultColWidth="16"'),
    'sheet-wide default row height/column width land in sheetFormatPr'
);

$s3->disconnectWorksheets();

$r3 = \PhpOffice\PhpSpreadsheet\IOFactory::load($styled);
$rs3 = $r3->getActiveSheet();
check($rs3->getCell('A1')->getValue() === 'Name', 'styled file header intact');
check($rs3->getCell('B3')->getFormattedValue() === '4.50', 'streamed number format renders');
check($rs3->getHighestRow() === 5000, 'styled file row count');
$r3->disconnectWorksheets();
@\unlink($styled);

// --- phase 3: validation, conditional, image, protection, chart, calc reads -----
$s4 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws4 = $s4->getActiveSheet();
$ws4->fromArray([['Status', 'Qty', 'Total'], ['open', 5, '=B2*2'], ['paid', 9, '=B3*2']]);

$v = $ws4->getCell('A2')->getDataValidation();
$v->setType(\PhpOffice\PhpSpreadsheet\Cell\DataValidation::TYPE_LIST)
    ->setFormula1('"open,paid,void"')->setAllowBlank(true)->setShowErrorMessage(true);

$rule = new \PhpOffice\PhpSpreadsheet\Style\Conditional();
$rule->setConditionType(\PhpOffice\PhpSpreadsheet\Style\Conditional::CONDITION_CELLIS)
    ->setOperatorType(\PhpOffice\PhpSpreadsheet\Style\Conditional::OPERATOR_GREATERTHAN)
    ->addCondition('6');
$rule->getStyle()->getFont()->setBold(true);
$ws4->getStyle('B2:B3')->setConditionalStyles([$rule]);

$png = \sys_get_temp_dir() . '/smoke-logo.png';
\file_put_contents($png, \base64_decode(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
));
$drawing = new \PhpOffice\PhpSpreadsheet\Worksheet\Drawing();
$drawing->setName('Logo')->setPath($png)->setCoordinates('E1')->setWidth(32);
$drawing->setWorksheet($ws4);

$ws4->getProtection()->setPassword('smoke')->setSheet(true);
$ws4->addNativeChart('E5', [
    'type' => 'col',
    'title' => 'Qty',
    'series' => [['name' => 'Worksheet!$B$1', 'categories' => 'Worksheet!$A$2:$A$3', 'values' => 'Worksheet!$B$2:$B$3']],
]);

$calc = $ws4->toArray(null, true, false);
check($calc[1][2] == 10 && $calc[2][2] == 18, 'bulk calculated read evaluates formulas');

$p3file = \sys_get_temp_dir() . '/smoke-phase3.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s4, 'Xlsx')->save($p3file);
check(\is_file($p3file) && \filesize($p3file) > 2000, 'phase-3 features saved (' . \filesize($p3file) . ' bytes)');
$s4->disconnectWorksheets();

$r4 = \PhpOffice\PhpSpreadsheet\IOFactory::load($p3file);
check($r4->getActiveSheet()->getCell('B3')->getValue() === 9.0, 'phase-3 file loads back with data intact');
$r4->disconnectWorksheets();
@\unlink($p3file);
@\unlink($png);

// streamed auto-filter rides the container patch (no degrade)
$s5 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws5 = $s5->getActiveSheet();
$big = [['Name', 'Qty']];
for ($i = 2; $i <= 2000; ++$i) {
    $big[] = ["row-$i", $i];
}
$ws5->fromArray($big);
$ws5->setAutoFilter('A1:B2000');
$affile = \sys_get_temp_dir() . '/smoke-filter.xlsx';
$t2 = \hrtime(true);
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s5, 'Xlsx')->save($affile);
$ms = (int) ((\hrtime(true) - $t2) / 1e6);
$s5->disconnectWorksheets();
$r5 = \PhpOffice\PhpSpreadsheet\IOFactory::load($affile);
check($r5->getActiveSheet()->getHighestRow() === 2000, "auto-filter patched container loads ({$ms}ms)");
$r5->disconnectWorksheets();
@\unlink($affile);

// --- wave 4.1: binders, properties, print titles, encryption, gradients ---------
final class SmokeBigIdBinder extends \PhpOffice\PhpSpreadsheet\Cell\DefaultValueBinder
{
    public function bindValue(\PhpOffice\PhpSpreadsheet\Cell\Cell $cell, mixed $value): bool
    {
        if (\is_numeric($value) && !\str_contains((string) $value, '.') && $value > 9007199254740992) {
            $cell->setValueExplicit((string) $value, \PhpOffice\PhpSpreadsheet\Cell\DataType::TYPE_STRING);

            return true;
        }

        return parent::bindValue($cell, $value);
    }
}

\PhpOffice\PhpSpreadsheet\Cell\Cell::setValueBinder(new SmokeBigIdBinder());
$s6 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws6 = $s6->getActiveSheet();
$s6->getProperties()->setTitle('Smoke Report')->setCreator('easy-excel')->setCompany('ACME');
$ws6->fromArray([['ID', 'Qty'], ['9007199254740995', 5], ['9007199254741002', 7]]);
$ws6->getStyle('A1:B1')->getFill()->setFillType('linear');
$ws6->getStyle('A1:B1')->getFill()->setRotation(90.0);
$ws6->getStyle('A1:B1')->getFill()->getStartColor()->setRGB('4472C4');
$ws6->getStyle('A1:B1')->getFill()->getEndColor()->setRGB('FFFFFF');
$ws6->getStyle('B2:B3')->getBorders()->getDiagonal()->setBorderStyle('thin');
$ws6->getStyle('B2:B3')->getBorders()->setDiagonalDirection(\PhpOffice\PhpSpreadsheet\Style\Borders::DIAGONAL_UP);
$ws6->getPageSetup()->setRowsToRepeatAtTopByStartAndEnd(1, 1);
$ws6->getPageSetup()->setPrintArea('A1:B3');
$ws6->mergeCells('A1:B1');
$ws6->unmergeCells('A1:B1');

$enc = \sys_get_temp_dir() . '/smoke-encrypted.xlsx';
$writer6 = new \PhpOffice\PhpSpreadsheet\Writer\Xlsx($s6);
$writer6->setPassword('smoke-pw');
$writer6->save($enc);
$s6->disconnectWorksheets();
\PhpOffice\PhpSpreadsheet\Cell\Cell::setValueBinder(new \PhpOffice\PhpSpreadsheet\Cell\DefaultValueBinder());
check(\is_file($enc) && \filesize($enc) > 1000, 'encrypted workbook saved (' . \filesize($enc) . ' bytes)');

$failed = false;
try {
    \PhpOffice\PhpSpreadsheet\IOFactory::load($enc);
} catch (\Throwable) {
    $failed = true;
}
check($failed, 'encrypted workbook rejects open without password');

$reader6 = new \PhpOffice\PhpSpreadsheet\Reader\Xlsx();
$reader6->setPassword('smoke-pw');
$r6 = $reader6->load($enc);
check($r6->getActiveSheet()->getCell('A2')->getValue() === '9007199254740995',
    'custom binder + encryption round-trip (big ID intact)');
check($r6->getActiveSheet()->getMergeCells() === [], 'unmerge removed the merge');
$r6->disconnectWorksheets();
@\unlink($enc);

// --- wave 4.2: read-back, iterators, default style -------------------------------
$s7 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws7 = $s7->getActiveSheet();
$s7->getDefaultStyle()->getFont()->setName('Arial')->setSize(9);
$ws7->getStyle('A1:B1')->getFont()->setBold(true);
$ws7->getStyle('B2:B3')->getNumberFormat()->setFormatCode('0.00%');
$ws7->fromArray([['Name', 'Rate'], ['a', 0.5], ['b', 0.25]]);

check($ws7->getStyle('A1')->getFont()->getBold() === true
    && $ws7->getStyle('A1')->getFont()->getName() === 'Arial',
    'style read-back mid-write (no degrade), default layered');
check($ws7->getStyle('B2')->getNumberFormat()->getFormatCode() === '0.00%', 'format read-back');

$iterated = [];
foreach ($ws7->getRowIterator(2) as $rowNum => $row7) {
    foreach ($row7->getCellIterator('A', 'A') as $cell7) {
        $iterated[] = $cell7->getValue();
    }
}
check($iterated === ['a', 'b'], 'row/cell iterators');

$w42 = \sys_get_temp_dir() . '/smoke-w42.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s7, 'Xlsx')->save($w42);
$s7->disconnectWorksheets();

$r7 = \PhpOffice\PhpSpreadsheet\IOFactory::load($w42);
$rs7 = $r7->getActiveSheet();
check($rs7->getStyle('A1')->getFont()->getBold() === true
    && $rs7->getStyle('A1')->getFont()->getName() === 'Arial'
    && $rs7->getStyle('C9')->getFont()->getName() === 'Arial',
    'loaded-file style read-back incl. default style on untouched cells');
$r7->disconnectWorksheets();
@\unlink($w42);

// --- wave 4.3: structure editing, views, write-after-save ------------------------
$s8 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws8 = $s8->getActiveSheet();
$ws8->fromArray([['r1'], ['r2'], ['r3']]);
$ws8->insertNewRowBefore(2, 1);
$ws8->setCellValue('A2', 'inserted');
$ws8->removeColumnByIndex(2); // no-op width-wise, exercises the path
$ws8->setShowGridlines(false);
$ws8->getSheetView()->setZoomScale(80);
$ws8->getTabColor()->setRGB('00B050');
$ws8->getHeaderFooter()->setOddFooter('&CPage &P of &N');
$ws8->getPageMargins()->setTop(1.1)->setBottom(1.1);

$w43 = \sys_get_temp_dir() . '/smoke-w43.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s8, 'Xlsx')->save($w43);

// post-save mutation must not be silently dropped (wave-4.3 finding)
$ws8->setCellValue('A1', 'EDITED');
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s8, 'Xlsx')->save($w43);
$s8->disconnectWorksheets();

$r8 = \PhpOffice\PhpSpreadsheet\IOFactory::load($w43);
$rs8 = $r8->getActiveSheet();
check($rs8->getCell('A1')->getValue() === 'EDITED', 'write-after-save persisted');
check($rs8->getCell('A2')->getValue() === 'inserted'
    && $rs8->getCell('A3')->getValue() === 'r2', 'row insertion shifted data');
$r8->disconnectWorksheets();

$s9 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws9 = $s9->getActiveSheet();
$ws9->setCellValue('A1', 'src');
$ws9->flush();
$copy9 = $s9->copySheet('Worksheet', 'Backup');
$front = $s9->createSheet(0);
check($copy9->getCell('A1')->getValue() === 'src' && $s9->getIndex($front) === 0,
    'sheet copy + createSheet(index)');
$s9->disconnectWorksheets();
@\unlink($w43);

// --- wave 4.4: rich text, memory drawing, chart, auto-filter column rules --------
$s10 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws10 = $s10->getActiveSheet();
$ws10->fromArray([['Region', 'Sales'], ['East', 2500], ['West', 1200], ['East', 900]]);

$rich = new \PhpOffice\PhpSpreadsheet\RichText\RichText();
$rich->createText('Total: ');
$rich->createTextRun('42')->getFont()->setBold(true);
$ws10->setCellValue('D1', $rich);

if (\function_exists('imagecreatetruecolor')) {
    $img = \imagecreatetruecolor(16, 8);
    $mem = new \PhpOffice\PhpSpreadsheet\Worksheet\MemoryDrawing();
    $mem->setName('px')->setImageResource($img)->setCoordinates('F1')->setWidth(32);
    $mem->setWorksheet($ws10);
}

$values = [new \PhpOffice\PhpSpreadsheet\Chart\DataSeriesValues('Number', 'Worksheet!$B$2:$B$4', null, 3)];
$categories = [new \PhpOffice\PhpSpreadsheet\Chart\DataSeriesValues('String', 'Worksheet!$A$2:$A$4', null, 3)];
$labels = [new \PhpOffice\PhpSpreadsheet\Chart\DataSeriesValues('String', 'Worksheet!$B$1', null, 1)];
$series = new \PhpOffice\PhpSpreadsheet\Chart\DataSeries(
    \PhpOffice\PhpSpreadsheet\Chart\DataSeries::TYPE_BARCHART,
    \PhpOffice\PhpSpreadsheet\Chart\DataSeries::GROUPING_CLUSTERED,
    [0], $labels, $categories, $values
);
$plotArea = new \PhpOffice\PhpSpreadsheet\Chart\PlotArea(null, [$series]);
$chart = new \PhpOffice\PhpSpreadsheet\Chart\Chart(
    'sales', new \PhpOffice\PhpSpreadsheet\Chart\Title('Sales by Region'),
    new \PhpOffice\PhpSpreadsheet\Chart\Legend(\PhpOffice\PhpSpreadsheet\Chart\Legend::POSITION_BOTTOM),
    $plotArea
);
$chart->setTopLeftPosition('H1');
$ws10->addChart($chart);

$ws10->getAutoFilter()->setRange('A1:B4');
$ws10->getAutoFilter()->getColumn('A')->createRule()->setRule(
    \PhpOffice\PhpSpreadsheet\Worksheet\AutoFilter\Column\Rule::AUTOFILTER_COLUMN_RULE_EQUAL, 'East'
);

$props10 = $s10->getProperties();
$props10->setTitle('Sales Report')->setCreator('easy-excel');
$props10->setCustomProperty('Reviewed', true);
$props10->setCustomProperty('Revision', 7, \PhpOffice\PhpSpreadsheet\Document\Properties::PROPERTY_TYPE_INTEGER);
check($props10->getCustomPropertyType('Revision') === 'i'
    && $props10->getCustomPropertyValue('Reviewed') === true, 'custom document properties');

$w44 = \sys_get_temp_dir() . '/smoke-w44.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s10, 'Xlsx')->save($w44);
$s10->disconnectWorksheets();
check(\is_file($w44) && \filesize($w44) > 3000, 'wave-4.4 workbook saved (' . \filesize($w44) . ' bytes)');

$r10 = \PhpOffice\PhpSpreadsheet\IOFactory::load($w44);
$rs10 = $r10->getActiveSheet();
check($rs10->getCell('D1')->getValue() === 'Total: 42', 'rich text plain value round-trips');
check($rs10->getCell('B2')->getValue() === 2500.0, 'data intact alongside chart/filter');
$r10->disconnectWorksheets();
@\unlink($w44);

// --- extension-less target path (excelize validates extensions; PhpSpreadsheet
// does not) -----------------------------------------------------------------
$noExt = \sys_get_temp_dir() . '/smoke-no-ext-' . \bin2hex(\random_bytes(4));
$s11 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$s11->getActiveSheet()->fromArray([['a', 'b'], [1, 2]]);
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s11, 'Xlsx')->save($noExt);
$s11->disconnectWorksheets();
check(\is_file($noExt) && !\is_file($noExt . '.eexcel.xlsx'),
    'extension-less save target exists with no leftover staging file');
// IOFactory::identify() dispatches on extension only (a pre-existing,
// separate limitation), so read back via an explicit reader as a consumer
// targeting extension-less paths would.
$r11 = \PhpOffice\PhpSpreadsheet\IOFactory::createReader('Xlsx')->load($noExt);
check($r11->getActiveSheet()->getCell('B2')->getValue() === 2.0, 'extension-less save round-trips');
$r11->disconnectWorksheets();
@\unlink($noExt);

// --- sparklines (PhpSpreadsheet 5.10) ---------------------------------------------
$s12 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws12 = $s12->getActiveSheet();
$ws12->fromArray([['q1', 'q2', 'q3'], [3, 5, 2], [-1, 4, 6]]);
$group12 = $ws12->addSparkline(
    new \PhpOffice\PhpSpreadsheet\Worksheet\Sparkline\Sparkline('D2', 'Worksheet!A2:C2'),
    \PhpOffice\PhpSpreadsheet\Worksheet\Sparkline\SparklineType::Column,
);
$group12->createSparkline('D3', 'Worksheet!A3:C3')->setDisplayNegative(true)->setColorSeries('FF00B050');
$w12 = \sys_get_temp_dir() . '/smoke-sparklines.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s12, 'Xlsx')->save($w12);
$s12->disconnectWorksheets();

$zip12 = new \ZipArchive();
$zip12->open($w12);
$sheet12 = (string) $zip12->getFromName('xl/worksheets/sheet1.xml');
$zip12->close();
check(\str_contains($sheet12, '<x14:sparklineGroup ') && \str_contains($sheet12, 'type="column"')
    && \str_contains($sheet12, '<xm:sqref>D3</xm:sqref>') && \str_contains($sheet12, 'FF00B050'),
    'sparkline group written to the worksheet extLst');
$r12 = \PhpOffice\PhpSpreadsheet\IOFactory::load($w12);
check($r12->getActiveSheet()->getCell('C3')->getValue() === 6.0, 'sparkline workbook loads back with data intact');
$loaded12 = $r12->getActiveSheet()->getSparklineGroupCollection();
check(\count($loaded12) === 1
    && $loaded12[0]->getType() === \PhpOffice\PhpSpreadsheet\Worksheet\Sparkline\SparklineType::Column
    && \count($loaded12[0]->getSparklines()) === 2 && $loaded12[0]->getDisplayNegative()
    && $loaded12[0]->getColorSeries() === 'FF00B050',
    'loaded file exposes its sparkline groups');
$again12 = \sys_get_temp_dir() . '/smoke-sparklines-again.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($r12, 'Xlsx')->save($again12);
$zipAgain12 = new \ZipArchive();
$zipAgain12->open($again12);
$sheetAgain12 = (string) $zipAgain12->getFromName('xl/worksheets/sheet1.xml');
$zipAgain12->close();
check(\substr_count($sheetAgain12, '<x14:sparklineGroup ') === 1, 're-saving a loaded file keeps its group once');
@\unlink($again12);
$r12->disconnectWorksheets();
@\unlink($w12);

// --- pivot tables (PhpSpreadsheet 5.10) ------------------------------------------
$s13 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$data13 = $s13->getActiveSheet()->setTitle('Data');
$data13->fromArray([['Region', 'Product', 'Amount'], ['East', 'Pens', 10], ['West', 'Pens', 20], ['East', 'Ink', 5]]);
$report13 = $s13->createSheet()->setTitle('Report');
(new \PhpOffice\PhpSpreadsheet\Worksheet\PivotTable\PivotTableBuilder($data13, 'A1:C4'))
    ->addRowField('Region')
    ->addColumnField('Product')
    ->addDataField('Amount', \PhpOffice\PhpSpreadsheet\Worksheet\PivotTable\PivotField::SUBTOTAL_SUM)
    ->build($report13, 'A3', 'Sales');
$w13 = \sys_get_temp_dir() . '/smoke-pivot.xlsx';
$writer13 = \PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s13, 'Xlsx');
$writer13->save($w13);
$writer13->save($w13); // a re-save replaces the table instead of duplicating it
$s13->disconnectWorksheets();

$zip13 = new \ZipArchive();
$zip13->open($w13);
$pivotXml13 = (string) $zip13->getFromName('xl/pivotTables/pivotTable1.xml');
$hasSecond13 = $zip13->locateName('xl/pivotTables/pivotTable2.xml') !== false;
$cacheXml13 = (string) $zip13->getFromName('xl/pivotCache/pivotCacheDefinition1.xml');
$zip13->close();
check(\str_contains($pivotXml13, 'name="Sales"') && \str_contains($pivotXml13, 'name="Sum of Amount"')
    && \str_contains($cacheXml13, 'refreshOnLoad="true"') && \str_contains($cacheXml13, 'sheet="Data"'),
    'pivot table and refresh-on-load cache written');
check(!$hasSecond13, 're-save replaced the pivot table rather than adding a second');
$r13 = \PhpOffice\PhpSpreadsheet\IOFactory::load($w13);
check($r13->getSheetByName('Data')->getCell('C3')->getValue() === 20.0, 'pivot workbook loads back with data intact');
$loaded13 = $r13->getSheetByName('Report')->getPivotTableByName('Sales');
check($loaded13 !== null && !$loaded13->isGenerated()
    && $loaded13->getRowFields()[0]->getName() === 'Region'
    && $loaded13->getColumnFields()[0]->getName() === 'Product'
    && $loaded13->getDataFields()[0]->getSubtotal() === 'sum'
    && $loaded13->getCacheDefinition()->getSourceWorksheet() === 'Data',
    'loaded file exposes its pivot table model');
$again13 = \sys_get_temp_dir() . '/smoke-pivot-again.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($r13, 'Xlsx')->save($again13);
$zipAgain13 = new \ZipArchive();
$zipAgain13->open($again13);
$keptOne13 = $zipAgain13->locateName('xl/pivotTables/pivotTable1.xml') !== false
    && $zipAgain13->locateName('xl/pivotTables/pivotTable2.xml') === false;
$zipAgain13->close();
check($keptOne13, 're-saving a loaded file keeps its pivot table once');
@\unlink($again13);
$r13->disconnectWorksheets();
@\unlink($w13);

// one column aggregated twice, and one both on the row axis and counted (5.13)
$s13b = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$data13b = $s13b->getActiveSheet()->setTitle('Data');
$data13b->fromArray([['Region', 'Amount'], ['North', 10], ['South', 20], ['North', 40]]);
(new \PhpOffice\PhpSpreadsheet\Worksheet\PivotTable\PivotTableBuilder($data13b, 'A1:B4'))
    ->addDataField('Region', 'count')
    ->addRowField('Region')
    ->addDataField('Amount', 'sum')
    ->addDataField('Amount', 'average', 'Mean')
    ->build($s13b->createSheet()->setTitle('Report'), 'A3', 'Multi');
$w13b = \sys_get_temp_dir() . '/smoke-pivot-multi.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s13b, 'Xlsx')->save($w13b);
$s13b->disconnectWorksheets();
$r13b = \PhpOffice\PhpSpreadsheet\IOFactory::load($w13b);
$multi13 = $r13b->getSheetByName('Report')->getPivotTableByName('Multi');
check($multi13 !== null && $multi13->getRowFields()[0]->getName() === 'Region'
    && \array_map(
        static fn (\PhpOffice\PhpSpreadsheet\Worksheet\PivotTable\PivotDataField $f): array => [$f->getName(), $f->getSubtotal(), $f->getCaption()],
        $multi13->getDataFieldDefinitions(),
    ) === [['Region', 'count', 'Count of Region'], ['Amount', 'sum', 'Sum of Amount'], ['Amount', 'average', 'Mean']],
    'every aggregation of a repeated pivot column survives a save and load');
$r13b->disconnectWorksheets();
@\unlink($w13b);

// --- report API: comments, images, cell inspection, auto-size off ---------------
$s14 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$ws14 = $s14->getActiveSheet();
$ws14->setCellValue('A1', 'a value wide enough to matter');
$ws14->getColumnDimension('A')->setWidth(12);
$ws14->getColumnDimension('A')->setAutoSize(true);
$ws14->getColumnDimension('A')->setAutoSize(false);
$ws14->getComment('B2')->getText()->createTextRun('keep');
$ws14->getComment('B3')->getText()->createTextRun('drop');
$ws14->removeComment('B3');
$png14 = \sys_get_temp_dir() . '/smoke-logo.png';
\file_put_contents($png14, \base64_decode('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='));
(new \PhpOffice\PhpSpreadsheet\Worksheet\Drawing())->setPath($png14)->setName('Logo')->setCoordinates('C3')->setWorksheet($ws14);
check($ws14->cellExists('A1') && !$ws14->cellExists('Z9'), 'cellExists sees only cells with content');
$w14 = \sys_get_temp_dir() . '/smoke-report.xlsx';
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s14, 'Xlsx')->save($w14);
$s14->disconnectWorksheets();

$r14 = \PhpOffice\PhpSpreadsheet\IOFactory::load($w14);
$ws14 = $r14->getActiveSheet();
$xml14 = (string) \file_get_contents('zip://' . $w14 . '#xl/worksheets/sheet1.xml');
check(\preg_match('/<col [^>]*width="12"/', $xml14) === 1, 'auto-size switched off keeps the set width');
check(\array_keys($ws14->getComments()) === ['B2']
    && $ws14->getComment('B2')->getText()->getPlainText() === 'keep', 'comments read back, the removed one is gone');
$logo14 = $ws14->getDrawingCollection()[0] ?? null;
check($logo14 !== null && $logo14->getName() === 'Logo' && $logo14->getCoordinates() === 'C3'
    && \md5_file($logo14->getPath()) === \md5_file($png14), 'a loaded picture reads back intact');
$logo14->setDescription('changed');
\PhpOffice\PhpSpreadsheet\IOFactory::createWriter($r14, 'Xlsx')->save($w14);
$r14->disconnectWorksheets();
$r14 = \PhpOffice\PhpSpreadsheet\IOFactory::load($w14);
$again14 = $r14->getActiveSheet()->getDrawingCollection();
check(\count($again14) === 1 && $again14[0]->getDescription() === 'changed', 'a changed picture replaces the old one');
$r14->disconnectWorksheets();
@\unlink($w14);
@\unlink($png14);

// a handle the extension does not know is an error, not a crash
check(\is_string(\easy_excel_clear_col_autosize(-1, 'Worksheet', 1, 1))
    && \is_string(\easy_excel_remove_comment(-1, 'Worksheet', 'A1'))
    && \is_string(\easy_excel_remove_images(-1, 'Worksheet', 'A1'))
    && \is_string(\easy_excel_get_comments(-1, 'Worksheet')[1])
    && \is_string(\easy_excel_get_images(-1, 'Worksheet')[1])
    && \is_string(\easy_excel_cell_exists(-1, 'Worksheet', 'A1')[1]), 'an unknown handle is reported');

// --- csv + load control surface ------------------------------------------------
$s2 = new \PhpOffice\PhpSpreadsheet\Spreadsheet();
$s2->getActiveSheet()->fromArray([['a', '-x', 'b,c']]);
$csv = \sys_get_temp_dir() . '/smoke.csv';
$w = \PhpOffice\PhpSpreadsheet\IOFactory::createWriter($s2, 'Csv');
$w->setSanitizeFormulas(true);
$w->save($csv);
$content = (string) \file_get_contents($csv);
check(\str_contains($content, "'-x") && \str_contains($content, '"b,c"'), 'csv guard + quoting');
$s2->disconnectWorksheets();
@\unlink($csv);

$stats = \easy_excel_stats();
check($stats[0] === 0, 'no leaked native handles');
check($stats[1] === 0, 'memory accounting back to zero');

echo "\nSMOKE PASS\n";
