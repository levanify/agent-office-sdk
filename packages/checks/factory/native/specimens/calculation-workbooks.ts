import type { Specimen } from '../specimen.ts'
import { workbook } from '../specimen.ts'
import { cells } from './cells.ts'
import { sums } from './sums.ts'

export const calculationWorkbooks: readonly Specimen[] = [
  sums({
    line: 'N05',
    name: 'hidden-rows-and-chosen-words',
    did: 'totals leave out hidden rows and text, conditions choose at a date limit, and repeated keys are looked up',
    before: [{ edit: 'setHidden', rows: 'Sheet1!2:2', hidden: true }],
    given: {
      H1: [[10], [20], ['x'], [null]],
      J1: [
        ['b', 1],
        ['a', 2],
        ['b', 3],
      ],
    },
    answers: [
      ['SUBTOTAL(9,H1:H4)', 30, 'SH-31'],
      ['SUBTOTAL(109,H1:H4)', 10, 'SH-31'],
      ['SUBTOTAL(101,H1:H4)', 10, 'SH-31'],
      ['SUBTOTAL(102,H1:H4)', 1, 'SH-31'],
      ['AGGREGATE(9,5,H1:H4)', 10, 'SH-31'],
      ['IF(DATE(2024,2,29)<DATE(2024,3,1),TEXT(1234.5,"#,##0.00"),"late")', '1,234.50', 'SH-32'],
      ['IF(DATE(2024,3,1)<DATE(2024,3,1),TEXT(1234.5,"#,##0.00"),"late")', 'late', 'SH-32'],
      ['XLOOKUP("b",J1:J3,K1:K3)', 1, 'SH-33'],
      ['XLOOKUP("b",J1:J3,K1:K3,0,0,-1)', 3, 'SH-33'],
      ['MATCH("z",J1:J3,0)', '#N/A', 'SH-33'],
    ],
  }),
  sums({
    line: 'N05',
    name: 'arrays-made-and-folded',
    did: 'arrays are sorted, made, mapped and folded, and random values themselves are not compared',
    given: { H1: [[3], [1], [2], [3], [5], [2]] },
    answers: [
      ['TEXTJOIN(",",TRUE,UNIQUE(SORT(FILTER(H1:H6,H1:H6>1))))', '2,3,5', 'SH-34'],
      ['ROWS(UNIQUE(SORT(FILTER(H1:H6,H1:H6>1))))', 3, 'SH-34'],
      ['COLUMNS(UNIQUE(SORT(FILTER(H1:H6,H1:H6>1))))', 1, 'SH-34'],
      ['LET(k,3,k*4+1)', 13, 'SH-36'],
      ['SUM(MAP({1,2,3},LAMBDA(x,x*x)))', 14, 'SH-36'],
      ['REDUCE(0,{1,2,3},LAMBDA(t,x,t+x))', 6, 'SH-36'],
      ['TEXTJOIN(",",TRUE,SCAN(0,{1,2,3},LAMBDA(t,x,t+x)))', '1,3,6', 'SH-36'],
      ['SUM(MAKEARRAY(2,3,LAMBDA(r,c,r*c)))', 18, 'SH-36'],
      ['TEXTJOIN(",",TRUE,SEQUENCE(2,3,10,5))', '10,15,20,25,30,35', 'SH-40'],
      ['TEXTJOIN(",",TRUE,SEQUENCE(3,1,1,2))', '1,3,5', 'SH-40'],
      ['ROWS(RANDARRAY(2,3))&"x"&COLUMNS(RANDARRAY(2,3))', '2x3', 'SH-40'],
      ['RANDARRAY(1,1,5,5,TRUE)', 5, 'SH-40'],
    ],
  }),
  sums({
    line: 'N05',
    name: 'cash-units-and-complex-numbers',
    did: 'cash flows, units and complex numbers',
    given: { H1: [[-100], [60], [60]] },
    answers: [
      ['ROUND(IRR(H1:H3),6)', 0.130662, 'SH-42'],
      ['ROUND(PMT(0.01,12,-1000),6)', 88.848789, 'SH-42'],
      ['ROUND(PV(0.01,12,-100),6)', 1125.507747, 'SH-42'],
      ['ROUND(NPV(0.1,110,121),6)', 200, 'SH-42'],
      ['ROUND(CONVERT(36,"km/h","m/s"),9)', 10, 'SH-43'],
      ['ROUND(CONVERT(2,"hr","mn"),9)', 120, 'SH-43'],
      ['IMPRODUCT("3+4j",IMCONJUGATE("3+4j"))', '25', 'SH-43'],
      ['IMSUM("1+2i","3-5i")', '4-3i', 'SH-43'],
      ['IMABS("3+4i")', 5, 'SH-43'],
      ['CONVERT(1,"m","g")', '#N/A', 'SH-43'],
      ['IMDIV(IMPRODUCT("3+4j","j"),"j")', '3+4j', 'SH-43'],
      ['IMPRODUCT("5-12i","j")', '#VALUE!', 'SH-43'],
      ['IMDIV(IMPRODUCT("5-12i","j"),"j")', '#VALUE!', 'SH-43'],
    ],
  }),
  {
    name: 'named-functions-and-scoped-names',
    program: 'Excel',
    make: () =>
      workbook(
        [
          { edit: 'addSheet', name: 'North' },
          cells('North!A1', [[10]]),
          { edit: 'setName', name: 'Basis', means: 'North!$A$1' },
          { edit: 'setName', sheet: 'North', name: 'Basis', means: '=33' },
          { edit: 'setName', name: 'Twice', means: '=LAMBDA(n,n*2)' },
        ],
        [
          cells('North!B1', [['=Basis']]),
          cells('Sheet1!A1', [['=Basis'], ['=Twice(21)'], ['=SUM(MAP({1,2},LAMBDA(x,Twice(x))))']]),
        ],
        [{ edit: 'renameSheet', sheet: 'North', name: 'Main desk' }],
      ),
    claims: [
      {
        line: 'S10',
        caps: ['SH-37'],
        did: 'a name of one sheet hides the name of the workbook there, also after the sheet is renamed',
        file: {
          'name Basis': "'Main desk'!$A$1",
          'name Main desk!Basis': '33',
          'Main desk!B1 value': 33,
          'Sheet1!A1 value': 10,
        },
      },
      {
        line: 'S10',
        caps: ['SH-44'],
        did: 'a function saved under a name is called alone and inside another function',
        file: { 'Sheet1!A2 value': 42, 'Sheet1!A3 value': 6 },
      },
    ],
  },
  {
    name: 'spills-cleared-and-resized',
    program: 'Excel',
    make: () =>
      workbook(
        [
          cells('Sheet1!H1', [[3]]),
          cells('Sheet1!A1', [['=SEQUENCE(H1)', '=SUM(A1#)', '=SEQUENCE(2)', '=IFERROR(SUM(C1#),"blocked")']]),
          cells('Sheet1!C2', [['in the way']]),
        ],
        [{ edit: 'clearCells', range: 'Sheet1!C2' }, cells('Sheet1!H1', [[5]])],
      ),
    claims: [
      {
        line: 'N12',
        caps: ['SH-38'],
        did: 'a result spills again, and the formula on it recovers, after the cell in its way is cleared',
        file: { 'Sheet1!C1 value': 1, 'Sheet1!C2 value': 2, 'Sheet1!D1 value': 3 },
      },
      {
        line: 'N12',
        caps: ['SH-39'],
        did: 'a sum over a whole spilled result follows when the result grows from three to five cells',
        file: { 'Sheet1!A5 value': 5, 'Sheet1!B1 value': 15 },
      },
    ],
  },
  {
    name: 'fixed-array-and-converging-cycle',
    program: 'Excel',
    make: () =>
      workbook([
        { edit: 'setCalculation', loops: true, loopCount: 100, loopChange: 0.0000001 },
        cells('Sheet1!A1', [
          [1, 2],
          [3, 4],
        ]),
        { edit: 'setArrayFormula', range: 'Sheet1!D1:E2', formula: '=A1:B2*2' },
        cells('Sheet1!G1', [['=(H1+1)/2', '=G1/2', '=ROUND(G1,5)', '=ROUND(H1,5)']]),
      ]),
    claims: [
      {
        line: 'N05',
        caps: ['SH-41'],
        did: 'one array formula fills a fixed block, and typing over a part of it is not compared',
        file: {
          'Sheet1!D1 formula kind': 'array',
          'Sheet1!D1 formula range': 'D1:E2',
          'Sheet1!D1 value': 2,
          'Sheet1!E1 value': 4,
          'Sheet1!D2 value': 6,
          'Sheet1!E2 value': 8,
        },
      },
      {
        line: 'N10',
        caps: ['SH-45'],
        did: 'two cells that need each other settle at two thirds and one third, and a cycle that never settles is not compared',
        file: { loops: true, 'Sheet1!I1 value': 0.66667, 'Sheet1!J1 value': 0.33333 },
      },
    ],
  },
]
