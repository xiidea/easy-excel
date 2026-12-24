<?php

declare(strict_types=1);

namespace EasyExcel\Compat;

use EasyExcel\Compat\Reader\Csv as CsvReader;
use EasyExcel\Compat\Reader\IReader;
use EasyExcel\Compat\Reader\Xlsx as XlsxReader;
use EasyExcel\Compat\Writer\Csv as CsvWriter;
use EasyExcel\Compat\Writer\Html as HtmlWriter;
use EasyExcel\Compat\Writer\IWriter;
use EasyExcel\Compat\Writer\Xlsx as XlsxWriter;

abstract class IOFactory
{
    public const READER_XLSX = 'Xlsx';
    public const READER_CSV = 'Csv';
    public const WRITER_XLSX = 'Xlsx';
    public const WRITER_CSV = 'Csv';
    public const WRITER_HTML = 'Html';

    /** @var array<string, class-string<IWriter>> */
    private static array $writers = [];

    /** @var array<string, class-string<IReader>> */
    private static array $readers = [];

    /** @param class-string<IWriter> $writerClass replaces a built-in writer of the same type */
    public static function registerWriter(string $writerType, string $writerClass): void
    {
        if (!\is_a($writerClass, IWriter::class, true)) {
            throw new Writer\Exception('Registered writers must implement ' . IWriter::class);
        }
        self::$writers[$writerType] = $writerClass;
    }

    /** @param class-string<IReader> $readerClass replaces a built-in reader of the same type */
    public static function registerReader(string $readerType, string $readerClass): void
    {
        if (!\is_a($readerClass, IReader::class, true)) {
            throw new Reader\Exception('Registered readers must implement ' . IReader::class);
        }
        self::$readers[$readerType] = $readerClass;
    }

    public static function createWriter(Spreadsheet $spreadsheet, string $writerType): IWriter
    {
        if (isset(self::$writers[$writerType])) {
            return new self::$writers[$writerType]($spreadsheet);
        }

        return match ($writerType) {
            self::WRITER_XLSX => new XlsxWriter($spreadsheet),
            self::WRITER_CSV => new CsvWriter($spreadsheet),
            self::WRITER_HTML => new HtmlWriter($spreadsheet),
            // 'Pdf' is deliberately absent, as it is upstream: Writer\Pdf is
            // abstract and the consumer picks a driver by class
            // (Writer\Pdf\Mpdf, \Tcpdf, \Dompdf, \Snappy).
            'Pdf' => throw new Exception(
                'easy-excel: Writer\Pdf is abstract — construct a driver directly, '
                . 'e.g. new Writer\Pdf\Mpdf($spreadsheet) or new Writer\Pdf\Snappy($spreadsheet)'
            ),
            default => throw new Exception(
                "easy-excel: writer \"$writerType\" is not supported yet (COMPAT.md lists supported formats)"
            ),
        };
    }

    public static function createReader(string $readerType): IReader
    {
        if (isset(self::$readers[$readerType])) {
            return new self::$readers[$readerType]();
        }

        return match ($readerType) {
            self::READER_XLSX => new XlsxReader(),
            self::READER_CSV => new CsvReader(),
            default => throw new Exception(
                "easy-excel: reader \"$readerType\" is not supported yet (COMPAT.md lists supported formats)"
            ),
        };
    }

    public static function load(string $filename, int $flags = 0, ?array $readers = null): Spreadsheet
    {
        return self::createReader(self::identify($filename))->load($filename);
    }

    public static function identify(string $filename, ?array $readers = null): string
    {
        $ext = \strtolower(\pathinfo($filename, PATHINFO_EXTENSION));

        return match ($ext) {
            'xlsx', 'xlsm', 'xltx', 'xltm' => self::READER_XLSX,
            'csv', 'tsv' => self::READER_CSV,
            default => throw new Exception("Unable to identify a reader for this file: $filename"),
        };
    }
}
