<?php

declare(strict_types=1);

namespace Writer\XLSX\Validation;

use DOMDocument;
use InvalidArgumentException;
use OpenSpout\Common\Entity\Row;
use OpenSpout\TestUsingResource;
use OpenSpout\Writer\XLSX\Options;
use OpenSpout\Writer\XLSX\Validation\CellReference;
use OpenSpout\Writer\XLSX\Validation\Rules\ListValidationRule;
use OpenSpout\Writer\XLSX\Validation\Rules\WholeNumberValidationRule;
use OpenSpout\Writer\XLSX\Validation\ValidationOperator;
use OpenSpout\Writer\XLSX\Writer;
use PHPUnit\Framework\Attributes\DataProvider;
use PHPUnit\Framework\TestCase;

/**
 * @internal
 */
final class CellReferenceTest extends TestCase
{
    public function testAbsoluteSingleCell(): void
    {
        $ref = new CellReference(0, 1, 0, 1);

        self::assertSame('$A$1:$A$1', $ref->serialize());
    }

    public function testAbsoluteRange(): void
    {
        $ref = new CellReference(0, 1, 2, 10);

        self::assertSame('$A$1:$C$10', $ref->serialize());
    }

    public function testRelativeSingleCell(): void
    {
        $ref = new CellReference(0, 1, 0, 1, absolute: false);

        self::assertSame('A1:A1', $ref->serialize());
    }

    public function testRelativeRange(): void
    {
        $ref = new CellReference(0, 1, 2, 10, absolute: false);

        self::assertSame('A1:C10', $ref->serialize());
    }

    public function testAbsoluteWithSheetName(): void
    {
        $ref = new CellReference(0, 1, 0, 10, sheetName: 'Sheet1');

        self::assertSame('Sheet1!$A$1:$A$10', $ref->serialize());
    }

    public function testRelativeWithSheetName(): void
    {
        $ref = new CellReference(0, 1, 0, 10, absolute: false, sheetName: 'Sheet1');

        self::assertSame('Sheet1!A1:A10', $ref->serialize());
    }

    public function testSheetNameWithSpacesIsQuoted(): void
    {
        $ref = new CellReference(0, 1, 0, 10, sheetName: 'Lookup Data');

        self::assertSame("'Lookup Data'!\$A\$1:\$A\$10", $ref->serialize());
    }

    #[DataProvider('provideSheetNameQuotingAndXmlEscapingCases')]
    public function testSheetNameQuotingAndXmlEscaping(string $sheetName, string $expectedPrefix): void
    {
        $ref = new CellReference(0, 1, 0, 10, sheetName: $sheetName);

        self::assertSame($expectedPrefix.'!$A$1:$A$10', $ref->serialize());
    }

    /**
     * @return iterable<string, array{string, string}>
     */
    public static function provideSheetNameQuotingAndXmlEscapingCases(): iterable
    {
        return [
            'simple name stays unquoted' => ['Sheet1', 'Sheet1'],
            'underscore and dot stay unquoted' => ['Lookup_Data.1', 'Lookup_Data.1'],
            'leading underscore stays unquoted' => ['_Lookup', '_Lookup'],
            'unicode letters stay unquoted' => ['Données', 'Données'],
            'identifier starting with R stays unquoted' => ['RowData', 'RowData'],
            'four-letter prefix stays unquoted' => ['Data1', 'Data1'],
            'trailing letters after digits stay unquoted' => ['A1B', 'A1B'],
            'ampersand with spaces' => ['Sales & Marketing', "'Sales &amp; Marketing'"],
            'ampersand without spaces' => ['R&D', "'R&amp;D'"],
            'angle brackets' => ['Sheet<1>', "'Sheet&lt;1&gt;'"],
            'double quotes stay literal in text node' => ['Sheet "A"', '\'Sheet "A"\''],
            'single quote is doubled and quoted' => ["O'Brien", "'O''Brien'"],
            'multiple single quotes' => ["A'B'C", "'A''B''C'"],
            'hyphen is quoted' => ['Q1-2026', "'Q1-2026'"],
            'leading digit is quoted' => ['2026', "'2026'"],
            'A1-style cell reference is quoted' => ['Q1', "'Q1'"],
            'three-letter cell reference is quoted' => ['Row1', "'Row1'"],
            'R1C1-style reference is quoted' => ['R1C1', "'R1C1'"],
            'RC shorthand is quoted' => ['RC', "'RC'"],
            'leading R1C1 row reference is quoted' => ['R5Z', "'R5Z'"],
            'leading R1C1 column reference is quoted' => ['C5A', "'C5A'"],
            'leading RC reference is quoted' => ['RC1X', "'RC1X'"],
            'cell reference with a leading zero is quoted' => ['Q01', "'Q01'"],
            'single R is quoted' => ['R', "'R'"],
            'single C is quoted' => ['C', "'C'"],
            'boolean TRUE is quoted' => ['TRUE', "'TRUE'"],
            'boolean false is quoted' => ['false', "'false'"],
            'disallowed XML character is replaced' => ["bell\x07", "'bell\u{FFFD}'"],
            'trailing newline is quoted' => ["Sheet1\n", "'Sheet1\n'"],
            'invalid UTF-8 is replaced' => ["invalid \xFF UTF-8", "'invalid \u{FFFD} UTF-8'"],
        ];
    }

    public function testWriterProducesValidXmlForValidationReferencingSpecialSheetName(): void
    {
        $resourcePath = (new TestUsingResource())->getGeneratedResourcePath('test_validation_cell_reference_sheet_name.xlsx');
        $options = new Options(tempFolder: (new TestUsingResource())->getTempFolderPath());
        $writer = new Writer($options);
        $writer->openToFile($resourcePath);
        $writer->addRow(Row::fromValues(['Choice', 'Limit']));

        $options->addValidation(
            topLeftColumn: 0,
            topLeftRow: 2,
            bottomRightColumn: 0,
            bottomRightRow: 5,
            rule: new ListValidationRule(new CellReference(0, 1, 0, 3, sheetName: 'Sales & Marketing')),
        );
        $options->addValidation(
            topLeftColumn: 1,
            topLeftRow: 2,
            bottomRightColumn: 1,
            bottomRightRow: 5,
            rule: new WholeNumberValidationRule(
                ValidationOperator::GreaterThan,
                new CellReference(0, 1, 0, 1, sheetName: "O'Brien"),
            ),
        );

        $writer->close();

        $xmlContents = file_get_contents('zip://'.$resourcePath.'#xl/worksheets/sheet1.xml');
        self::assertNotFalse($xmlContents);

        $dom = new DOMDocument();
        self::assertTrue($dom->loadXML($xmlContents), 'The sheet must be valid XML');

        $formulas = $dom->getElementsByTagName('formula1');
        self::assertCount(2, $formulas);
        self::assertSame("'Sales & Marketing'!\$A\$1:\$A\$3", $formulas->item(0)?->textContent);
        self::assertSame("'O''Brien'!\$A\$1:\$A\$1", $formulas->item(1)?->textContent);
    }

    public function testMultiLetterColumn(): void
    {
        $ref = new CellReference(26, 1, 26, 1);

        self::assertSame('$AA$1:$AA$1', $ref->serialize());
    }

    public function testInvertedRowsThrows(): void
    {
        $this->expectException(InvalidArgumentException::class);

        new CellReference(0, 10, 0, 1);
    }

    public function testInvertedColumnsThrows(): void
    {
        $this->expectException(InvalidArgumentException::class);

        new CellReference(5, 1, 2, 10);
    }
}
