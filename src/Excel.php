<?php

declare(strict_types=1);

namespace Fazton;

use Fazton\ExcelWriter;
use Fazton\ExcelReader;

/**
 * Facade class for accessing ExcelWriter and ExcelReader.
 */
final class Excel
{
    public static function create(): ExcelWriter
    {
        return ExcelWriter::create();
    }

    public static function load(string $filePath): ExcelReader
    {
        return (new ExcelReader())->load($filePath);
    }
}
