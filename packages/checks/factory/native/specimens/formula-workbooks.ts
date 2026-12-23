import type { WorkbookEdit } from '@office/sheet'
import type { Scalar } from '../parts.ts'
import { type Specimen, workbook } from '../specimen.ts'

type Entry = string | number | boolean | null | { readonly kind: 'text'; readonly text: string }
interface Sums {
  readonly line: string
  readonly name: string
  readonly did: string
  readonly given?: Readonly<Record<string, readonly (readonly Entry[])[]>>
  readonly before?: readonly WorkbookEdit[]
  readonly answers: readonly (readonly [string, Scalar])[]
}
const typed = (rows: readonly (readonly Entry[])[]): Entry[][] => rows.map((row) => [...row])
function sums({ line, name, did, given = {}, before = [], answers }: Sums): Specimen {
  return {
    name,
    program: 'Excel',
    make: () =>
      workbook([
        ...before,
        ...Object.entries(given).map(([at, rows]) => ({ edit: 'setCells' as const, at: at.includes('!') ? at : 'Sheet1!' + at, values: typed(rows) })),
        ...answers.map(([formula], n) => ({ edit: 'setCells' as const, at: 'Sheet1!A' + (n * 2 + 1), values: [['=' + formula]] })),
      ]),
    claims: answers.map(([formula, expected], n) => ({ line, did: did + ': ' + formula, file: { ['Sheet1!A' + (n * 2 + 1) + ' value']: expected } })),
  }
}
const text = (words: string): Entry => ({ kind: 'text', text: words })
const nested = (depth: number): string => Array.from({ length: depth }, (_, n) => 'IF($H$1=' + (n + 1) + ',' + (n + 1) * 10 + ',').join('') + '0' + ')'.repeat(depth)

export const formulaWorkbooks: readonly Specimen[] = [
  sums({
    line: 'N06', name: 'blank-zero-empty', did: 'blank, zero and empty text',
    given: { H1: [[null], [0], ['=""'], [5]] },
    answers: [
      ['SUM(H1:H4)', 5], ['AVERAGE(H1:H4)', 2.5], ['COUNT(H1:H4)', 2], ['COUNTA(H1:H4)', 3], ['COUNTBLANK(H1:H4)', 2], ['H1=0', true], ['H1=""', true], ['H3=0', false], ['H3=""', true],
      ['H1&"x"', 'x'], ['IF(H1,1,2)', 2], ['ISBLANK(H3)', false], ['ISBLANK(H1)', true], ['H1+1', 1], ['H3+1', '#VALUE!'], ['MAX(H1)', 0], ['N(H3)', 0], ['PRODUCT(H1:H1,4)', 4], ['MIN(H1:H4)', 0],
    ],
  }),
  sums({
    line: 'N07', name: 'conditions', did: 'conditions on numbers and text',
    given: { H1: [[5, 1], [text('5'), 2], ['apple', 4], ['5a', 8], [6, 16], ['Apple pie', 32], ['a*b', 64]] },
    answers: [
      ['COUNTIF(H1:H7,"5")', 2], ['COUNTIF(H1:H7,5)', 2], ['COUNTIF(H1:H7,">5")', 1], ['COUNTIF(H1:H7,"<>5")', 5], ['COUNTIF(H1:H7,"app*")', 2], ['COUNTIF(H1:H7,"APPLE")', 1], ['COUNTIF(H1:H7,"?a")', 1],
      ['COUNTIF(H1:H7,"a~*b")', 1], ['SUMIF(H1:H7,"5",I1:I7)', 3], ['SUMIF(H1:H7,">=5",I1:I7)', 17], ['SUMIFS(I1:I7,H1:H7,"a*",I1:I7,">4")', 96], ['COUNTIFS(I1:I7,">1",I1:I7,"<=16")', 4], ['AVERAGEIF(I1:I7,">16")', 48], ['MAXIFS(I1:I7,H1:H7,"app*")', 32],
    ],
  }),
  sums({
    line: 'N08', name: 'rounding', did: 'rounding and tiny leftovers',
    answers: [
      ['0.1+0.2-0.3', 0], ['0.5-0.4-0.1', 0], ['1*(0.5-0.4-0.1)', -2.7755575615628914e-17], ['ROUND(2.5,0)', 3], ['ROUND(-2.5,0)', -3], ['ROUND(1234.5,-2)', 1200], ['ROUND(1.005,2)', 1.01], ['ROUND(2.675,2)', 2.68],
      ['ROUNDDOWN(-1.5,0)', -1], ['ROUNDUP(-1.1,0)', -2], ['MROUND(7,3)', 6], ['INT(-1.5)', -2], ['TRUNC(-1.5)', -1], ['CEILING(-2.5,-2)', -4], ['FLOOR(-2.5,-2)', -2], ['MOD(-3,2)', 1], ['MOD(3,-2)', -1], ['EVEN(3)', 4], ['ODD(2)', 3],
      ['1=1.0000000000000001', true], ['CEILING.MATH(-2.5)', -2], ['FLOOR.MATH(-2.5)', -3], ['QUOTIENT(-7,2)', -3],
    ],
  }),
  sums({
    line: 'N09', name: 'errors', did: 'errors passed on or caught',
    given: { H1: [['=1/0'], ['=NA()'], [3]] },
    answers: [
      ['1/0', '#DIV/0!'], ['NA()', '#N/A'], ['VALUE("x")', '#VALUE!'], ['SQRT(-1)', '#NUM!'], ['IFERROR(1/0,"none")', 'none'], ['IFNA(NA(),1)', 1], ['IFNA(1/0,1)', '#DIV/0!'], ['NA()+1/0', '#N/A'], ['1/0+NA()', '#DIV/0!'], ['SUM(H1:H3)', '#DIV/0!'],
      ['ISERR(NA())', false], ['ISERROR(H2)', true], ['ERROR.TYPE(H1)', 2], ['ERROR.TYPE(H2)', 7], ['AGGREGATE(9,6,H1:H3)', 3], ['IF(FALSE,1/0,2)', 2], ['AND(TRUE,H3=3)', true], ['OR(H3=3,H1)', '#DIV/0!'], ['COUNT(H1:H3)', 1], ['COUNTA(H1:H3)', 3],
    ],
  }),
  sums({
    line: 'N03', name: 'formula-forms', did: 'each way to write a formula',
    before: [
      { edit: 'addSheet', name: 'Second' },
      { edit: 'addSheet', name: 'Third part' },
      { edit: 'setCells', at: 'Second!A1', values: [[20]] },
      { edit: 'setCells', at: "'Third part'!A1", values: [[300]] },
    ],
    given: { H1: [[1, 10], [2, 20], [3, 30]], Z1: [[7], [8]] },
    answers: [
      ['-2^2', 4], ['2^3^2', 64], ['-(2^2)', -4], ['"a"="A"', true], ['SUM(H1:I2 H2:I3)', 22], ['SUM((H1:H2,I3))', 33], ['SUM({1,2;3,4})', 10], ['50%*200', 100], ["SUM('Second:Third part'!A1)", 320], ['SUM(Z:Z)', 15], ["'Third part'!A1+Second!A1", 320],
      ['--"5"', 5], ['"1"+1', 2], ['TRUE+TRUE', 2], ['1&2', '12'], ['5>"a"', false], ['TRUE>"z"', true], ['SUM(2:2)', 30], ['2*3%', 0.06], ['SUM(+H1,-H2)', -1],
    ],
  }),
  sums({
    line: 'N04', name: 'nesting', did: 'functions inside functions',
    given: { H1: [[64], [3]] },
    answers: [
      [nested(64), 640], ['ROUND(SUM(ABS(MIN(-4,MAX(1,H2))),SQRT(POWER(H2,2))),LEN(LEFT("abc",1)))', 7], ['IF(AND(OR(H2=1,H2=3),NOT(ISBLANK(H2))),UPPER(MID("harbour",2,3)),"no")', 'ARB'], ['SUM(IF(MOD(ROW(1:4),2)=0,ROW(1:4),0))', 6],
    ],
  }),
  sums({
    line: 'N11', name: 'chosen-ranges', did: 'a formula chooses its own range',
    before: [{ edit: 'addSheet', name: 'Costs' }, { edit: 'setCells', at: 'Costs!B2', values: [[55]] }],
    given: { H1: [[1, 10], [2, 20], [3, 30], [4, 40], ['Costs', 'B2']] },
    answers: [
      ['SUM(OFFSET(H1,1,0,2,1))', 5], ['SUM(INDEX(H1:I4,0,2))', 100], ['SUM(H1:INDEX(H1:H4,3))', 6], ['INDIRECT("H"&2)', 2], ['INDIRECT(H5&"!"&I5)', 55], ['SUM(INDIRECT("R1C8:R4C8",FALSE))', 10], ['SUM(CHOOSE(2,H1:H4,I1:I4))', 100],
      ['ROWS(OFFSET(H1,0,0,3,2))', 3], ['INDIRECT("Missing!A1")', '#REF!'], ['INDEX(H1:I4,3,2)', 30], ['SUM(OFFSET(H1:H2,2,1))', 70], ['ADDRESS(2,3)', '$C$2'],
    ],
  }),
  sums({
    line: 'N17', name: 'lookups', did: 'the nearest value is looked up',
    given: { H1: [[10, 'ten'], [20, 'twenty'], [30, 'thirty'], [40, 'forty']], K1: [[9], [7], [5], [3]], M1: [['apple'], ['banana'], [5], ['cherry']] },
    answers: [
      ['VLOOKUP(25,H1:I4,2)', 'twenty'], ['VLOOKUP(25,H1:I4,2,FALSE)', '#N/A'], ['VLOOKUP(5,H1:I4,2)', '#N/A'], ['VLOOKUP(99,H1:I4,2)', 'forty'], ['MATCH(25,H1:H4)', 2], ['MATCH(6,K1:K4,-1)', 2], ['MATCH(30,H1:H4,0)', 3], ['LOOKUP(35,H1:H4,I1:I4)', 'thirty'],
      ['XLOOKUP(25,H1:H4,I1:I4,"none")', 'none'], ['XLOOKUP(25,H1:H4,I1:I4,"none",-1)', 'twenty'], ['XLOOKUP(25,H1:H4,I1:I4,"none",1)', 'thirty'], ['XMATCH(30,H1:H4)', 3], ['MATCH("BANANA",M1:M4,0)', 2], ['MATCH("ch*",M1:M4,0)', 4], ['INDEX(I1:I4,MATCH(40,H1:H4,0))', 'forty'], ['HLOOKUP("ten",H1:I4,3,FALSE)', 'thirty'],
    ],
  }),
  sums({
    line: 'N18', name: 'typed-as-text', did: 'dates and numbers are read from text',
    answers: [
      ['"2021-01-01"+0', 44197], ['DATEVALUE("15 Mar 2024")', 45366], ['"10%"+0', 0.1], ['"1,234.5"+0', 1234.5], ['VALUE("1:30")', 0.0625], ['VALUE(" 12 ")', 12], ['"1e3"+0', 1000], ['TIMEVALUE("18:00")', 0.75], ['VALUE("(5)")', -5], ['"abc"+0', '#VALUE!'],
    ],
  }),
  sums({
    line: 'N19', name: 'arrays-and-columns', did: 'whole arrays and columns',
    given: { H1: [['North', 10], ['South', 20], ['North', 30]] },
    answers: [
      ['SUMPRODUCT((H1:H3="North")*I1:I3)', 40], ['SUMPRODUCT(--(I1:I3>10),I1:I3)', 50], ['SUM(I:I)', 60], ['COUNTIF(H:H,"North")', 2], ['SUMPRODUCT(I1:I3,I1:I2)', '#VALUE!'], ['MAX(IF(H1:H3="North",I1:I3))', 30], ['SUM((I1:I3>10)*1)', 2], ['SUM(LEN(H1:H3))', 15], ['SUMPRODUCT(MMULT({1,2;3,4},{1;1}))', 10],
    ],
  }),
  sums({
    line: 'N24', name: 'wrong-shapes', did: 'wrong shapes and places are refused',
    given: { H1: [[1, 2], [3, 4], [5, 6]] },
    answers: [
      ['SUMIFS(H1:H3,I1:I2,">0")', '#VALUE!'], ['OFFSET(A1,-1,0)', '#REF!'], ['INDEX(H1:I3,4,1)', '#REF!'], ['VLOOKUP(1,H1:I3,3,FALSE)', '#REF!'], ['VLOOKUP(1,H1:I3,0,FALSE)', '#VALUE!'], ['CHOOSE(5,1,2)', '#VALUE!'], ['SUM(MMULT({1,2},{1,2}))', '#VALUE!'], ['COUNTIFS(H1:H3,1,I1:I2,2)', '#VALUE!'],
      ['LEFT("abc",-1)', '#VALUE!'], ['DATE(-1,1,1)', '#NUM!'], ['LARGE(H1:H3,4)', '#NUM!'], ['SMALL(H1:H3,0)', '#NUM!'], ['REPT("a",-1)', '#VALUE!'],
    ],
  }),
  sums({
    line: 'N05', name: 'common-functions', did: 'commonly used functions with whole results',
    given: { H1: [[4], [8], [15], [16], [23], [42]] },
    answers: [
      ['SUM(H1:H6)', 108], ['AVERAGE(H1:H6)', 18], ['MEDIAN(H1:H6)', 15.5], ['MAX(H1:H6)', 42], ['MIN(H1:H6)', 4], ['LARGE(H1:H6,2)', 23], ['RANK(16,H1:H6)', 3], ['SUBTOTAL(9,H1:H6)', 108], ['PRODUCT(H1:H2)', 32], ['ABS(-3)', 3], ['POWER(2,10)', 1024], ['SIGN(-2)', -1], ['FACT(5)', 120], ['COMBIN(5,2)', 10], ['GCD(12,18)', 6], ['LCM(4,6)', 12],
      ['LEN("harbour")', 7], ['LEFT("harbour",3)', 'har'], ['RIGHT("harbour",2)', 'ur'], ['MID("harbour",2,3)', 'arb'], ['UPPER("ab")', 'AB'], ['PROPER("north berth")', 'North Berth'], ['TRIM("  a   b ")', 'a b'], ['SUBSTITUTE("a-b-a","a","x",2)', 'a-b-x'], ['REPLACE("harbour",1,3,"P")', 'Pbour'], ['FIND("b","harbour")', 4], ['SEARCH("B","harbour")', 4],
      ['TEXTJOIN(",",TRUE,"a","","b")', 'a,b'], ['CONCAT("a",1)', 'a1'], ['TEXT(1234.5,"#,##0.00")', '1,234.50'], ['TEXT(46387,"yyyy-mm-dd")', '2026-12-31'], ['EXACT("a","A")', false], ['DATE(2024,2,30)', 45352], ['YEAR(46387)', 2026], ['MONTH(46387)', 12], ['DAY(46387)', 31], ['WEEKDAY(46387)', 5], ['EDATE(DATE(2024,1,31),1)', 45351], ['EOMONTH(DATE(2024,1,15),1)', 45351],
      ['NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,31))', 23], ['WORKDAY(DATE(2024,1,1),5)', 45299], ['DATEDIF(DATE(2020,1,15),DATE(2024,3,10),"y")', 4], ['DAYS360(DATE(2024,1,1),DATE(2024,12,31))', 360], ['YEARFRAC(DATE(2024,1,1),DATE(2024,7,1))', 0.5], ['WEEKNUM(DATE(2024,1,8))', 2], ['ISOWEEKNUM(DATE(2024,1,1))', 1],
      ['IF(1>2,"a","b")', 'b'], ['IFS(FALSE,1,TRUE,2)', 2], ['SWITCH(3,1,"a",3,"c","z")', 'c'], ['XOR(TRUE,TRUE)', false], ['NPV(0,1,2,3)', 6], ['SLN(1000,100,9)', 100], ['ROMAN(14)', 'XIV'], ['BIN2DEC("1010")', 10], ['HEX2DEC("FF")', 255], ['VAR.P({2,4,4,4,5,5,7,9})', 4], ['STDEV.P({2,4,4,4,5,5,7,9})', 2],
    ],
  }),
  {
    name: 'spills',
    program: 'Excel',
    make: () =>
      workbook([
        { edit: 'setCells', at: 'Sheet1!H1', values: [[3], [1], [2]] },
        { edit: 'setCells', at: 'Sheet1!A1', values: [['=SEQUENCE(3)', '=SUM(A1#)', '=SORT(H1:H3)', '=SEQUENCE(2)']] },
        { edit: 'setCells', at: 'Sheet1!D2', values: [['in the way']] },
        { edit: 'setCells', at: 'Sheet1!E1', values: [['=COUNT(FILTER(H1:H3,H1:H3>1))', '=TRANSPOSE({1;2})']] },
      ]),
    claims: [
      {
        line: 'N12',
        did: 'results spill into neighbouring cells, one is blocked by a filled cell and one is used by another formula',
        file: { 'Sheet1!A1 value': 1, 'Sheet1!A2 value': 2, 'Sheet1!A3 value': 3, 'Sheet1!B1 value': 6, 'Sheet1!C1 value': 1, 'Sheet1!C2 value': 2, 'Sheet1!C3 value': 3, 'Sheet1!D2 value': 'in the way', 'Sheet1!E1 value': 2, 'Sheet1!F1 value': 1, 'Sheet1!G1 value': 2 },
        live: { 'Sheet1!D1 shown': '#SPILL!', 'Sheet1!A3 shown': 3 },
      },
    ],
  },
]
