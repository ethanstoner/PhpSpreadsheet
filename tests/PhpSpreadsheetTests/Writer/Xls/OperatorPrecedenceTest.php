<?php

declare(strict_types=1);

namespace PhpOffice\PhpSpreadsheetTests\Writer\Xls;

use PhpOffice\PhpSpreadsheet\Spreadsheet;
use PhpOffice\PhpSpreadsheet\Writer\Xls\Parser;
use PhpOffice\PhpSpreadsheetTests\Functional\AbstractFunctional;
use PHPUnit\Framework\Attributes\DataProvider;

class OperatorPrecedenceTest extends AbstractFunctional
{
    private const ONE = '1e0100';
    private const TWO = '1e0200';
    private const THREE = '1e0300';
    private const ADD = '03';
    private const SUB = '04';
    private const MUL = '05';
    private const POWER = '07';
    private const CONCAT = '08';
    private const GT = '0d';
    private const UMINUS = '13';
    private const PERCENT = '14';
    private const PAREN = '15';

    /**
     * Excel calculates from the order of the tokens, not from the text of the formula.
     */
    #[DataProvider('tokenProvider')]
    public function testTokens(string $expected, string $formula): void
    {
        $spreadsheet = new Spreadsheet();
        $parser = new Parser($spreadsheet);
        $parser->parse($formula);
        self::assertSame($expected, bin2hex($parser->toReversePolish()));
        $spreadsheet->disconnectWorksheets();
    }

    public static function tokenProvider(): array
    {
        return [
            'power before plus' => [self::ONE . self::TWO . self::THREE . self::POWER . self::ADD, '1+2^3'],
            'power before times' => [self::TWO . self::THREE . self::TWO . self::POWER . self::MUL, '2*3^2'],
            'power from left to right' => [self::TWO . self::THREE . self::POWER . self::TWO . self::POWER, '2^3^2'],
            'sign before plus' => [self::ONE . self::UMINUS . self::TWO . self::ADD, '-1+2'],
            'sign before minus' => [self::ONE . self::UMINUS . self::TWO . self::SUB, '-1-2'],
            'sign before power' => [self::TWO . self::UMINUS . self::TWO . self::POWER, '-2^2'],
            'negative exponent' => [self::TWO . self::ONE . self::UMINUS . self::POWER, '2^-1'],
            'percent before power' => [self::TWO . self::THREE . self::PERCENT . self::POWER, '2^3%'],
            'percent at the end' => [self::ONE . self::TWO . self::PERCENT . self::SUB, '1-2%'],
            'plus before concatenation' => [self::ONE . self::TWO . self::THREE . self::ADD . self::CONCAT, '1&2+3'],
            'comparison in parentheses' => [self::TWO . self::ONE . self::GT . self::PAREN . self::THREE . self::MUL, '(2>1)*3'],
        ];
    }

    #[DataProvider('formulaProvider')]
    public function testNothingIsDropped(string|int|float|bool $expected, string $formula): void
    {
        $spreadsheet = new Spreadsheet();
        $sheet = $spreadsheet->getActiveSheet();
        $sheet->setCellValue('A1', 5);
        $sheet->setCellValue('B1', 6);
        $sheet->setCellValue('C1', $formula);

        $reloaded = $this->writeAndReload($spreadsheet, 'Xls');
        $spreadsheet->disconnectWorksheets();
        $cell = $reloaded->getActiveSheet()->getCell('C1');
        self::assertSame($formula, $cell->getValue());
        self::assertSame($expected, $cell->getCalculatedValue());
        $reloaded->disconnectWorksheets();
    }

    public static function formulaProvider(): array
    {
        return [
            'starts with text' => ['Total: 11', '="Total: "&SUM(A1:B1)'],
            'several texts' => ['a5b', '="a"&A1&"b"'],
            'sum, then text' => ['6x', '=A1+1&"x"'],
            'starts with text, then comparison' => [false, '="x"=A1'],
            'percent of a cell' => [0.05, '=A1%'],
            'percent of parentheses' => [0.11, '=(A1+B1)%'],
            'percent, then times' => [0.1, '=A1%*2'],
            'percent twice' => [0.0005, '=A1%%'],
            'comparison in parentheses' => [2, '=(A1>1)*2'],
        ];
    }
}
