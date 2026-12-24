<?php

declare(strict_types=1);

namespace OpenSpout\Writer\XLSX\Validation;

use InvalidArgumentException;
use OpenSpout\Writer\Common\Helper\CellHelper;

final readonly class CellReference
{
    /**
     * @param 0|positive-int $fromColumnIndex
     * @param positive-int   $fromRow
     * @param 0|positive-int $toColumnIndex
     * @param positive-int   $toRow
     */
    public function __construct(
        public int $fromColumnIndex,
        public int $fromRow,
        public int $toColumnIndex,
        public int $toRow,
        public bool $absolute = true,
        public ?string $sheetName = null,
    ) {
        if ($this->fromRow > $this->toRow || $this->fromColumnIndex > $this->toColumnIndex) {
            throw new InvalidArgumentException('Top-left cell must not be below or to the right of bottom-right cell.');
        }
    }

    public function serialize(): string
    {
        $prefix = $this->absolute ? '$' : '';

        $reference = \sprintf(
            '%s%s%s:%s%s%s',
            $prefix,
            CellHelper::getColumnLettersFromColumnIndex($this->fromColumnIndex),
            $prefix.$this->fromRow,
            $prefix,
            CellHelper::getColumnLettersFromColumnIndex($this->toColumnIndex),
            $prefix.$this->toRow,
        );

        if (null !== $this->sheetName) {
            return self::formatSheetName($this->sheetName).'!'.$reference;
        }

        return $reference;
    }

    /**
     * Quotes a sheet name when required by Excel formula syntax (doubling any
     * single quotes inside) and escapes it for XML element text content.
     */
    private static function formatSheetName(string $sheetName): string
    {
        $needsQuotes = 1 !== preg_match('/^[\p{L}_][\p{L}\p{N}_.]*$/u', $sheetName)
            || 1 === preg_match('/^(?:[A-Za-z]{1,3}[1-9]\d*|r\d*(?:c\d*)?|c\d*|true|false)$/i', $sheetName);

        $formatted = $needsQuotes
            ? "'".str_replace("'", "''", $sheetName)."'"
            : $sheetName;

        return htmlspecialchars($formatted, ENT_XML1 | ENT_DISALLOWED | ENT_SUBSTITUTE, 'UTF-8');
    }
}
