import type { WorkbookEdit } from '@office/sheet'
import { type Specimen, workbook } from '../specimen.ts'

const berths: WorkbookEdit = {
  edit: 'setCells',
  at: 'Sheet1!A1',
  values: [
    ['Berth', 'Length'],
    ['North', 10],
    ['South', 20],
    ['East', 30],
  ],
}
export const dataWorkbooks: readonly Specimen[] = [
  {
    name: 'tables',
    program: 'Excel',
    make: () =>
      workbook(
        [
          {
            edit: 'setCells',
            at: 'Sheet1!A1',
            values: [
              ['Berth', 'Length', 'Fee'],
              ['North', 10, null],
              ['South', 20, null],
            ],
          },
          { edit: 'setTable', range: 'Sheet1!A1:C3', name: 'Berths', style: 'TableStyleMedium2' },
          { edit: 'setCells', at: 'Sheet1!C2', values: [['=[@Length]*2'], ['=[@Length]*2']] },
          {
            edit: 'setCells',
            at: 'Sheet1!E1',
            values: [['=SUM(Berths[Length])'], ['=SUM(Berths[Fee])'], ['=ROWS(Berths[#All])']],
          },
        ],
        [{ edit: 'setCells', at: 'Sheet1!B1', values: [['Metres']] }],
      ),
    claims: [
      {
        line: 'S11',
        caps: ['SH-30'],
        did: 'a table with a calculated column is made and a heading that formulas use is renamed',
        file: {
          'table Berths range': 'Sheet1!A1:C3',
          'table Berths columns': 'Berth | Metres | Fee',
          'table Berths style': 'TableStyleMedium2',
          'Sheet1!C3 value': 40,
          'Sheet1!E1 value': 30,
          'Sheet1!E1 formula in file': '=SUM(Berths[Metres])',
          'Sheet1!E2 value': 60,
          'Sheet1!E3 value': 3,
        },
      },
    ],
  },
  {
    name: 'sorted',
    program: 'Excel',
    make: () =>
      workbook(
        [
          {
            edit: 'setCells',
            at: 'Sheet1!A1',
            values: [
              ['Key', 'Was'],
              ['b', 1],
              [10, 2],
              [null, 3],
              ['a', 4],
              [2, 5],
              [true, 6],
            ],
          },
          { edit: 'setCells', at: 'Sheet1!D1', values: [['=B2'], ['=SUM(B2:B7)']] },
        ],
        [{ edit: 'sort', range: 'Sheet1!A1:B7', by: [{ column: 'Key' }] }],
      ),
    claims: [
      {
        line: 'S12',
        did: 'numbers, text, a truth value and a blank are sorted upwards',
        file: {
          'Sheet1!B2 value': 5,
          'Sheet1!B3 value': 2,
          'Sheet1!B4 value': 4,
          'Sheet1!B5 value': 1,
          'Sheet1!B6 value': 6,
          'Sheet1!B7 value': 3,
          'Sheet1!D1 value': 5,
          'Sheet1!D2 value': 21,
        },
      },
    ],
  },
  {
    name: 'filtered',
    program: 'Excel',
    make: () =>
      workbook(
        [berths, { edit: 'setCells', at: 'Sheet1!D1', values: [['=SUBTOTAL(9,B2:B4)']] }],
        [
          {
            edit: 'setFilter',
            range: 'Sheet1!A1:B4',
            columns: [{ column: 'Length', conditions: [{ is: 'greaterThan', value: 15 }] }],
          },
        ],
      ),
    claims: [
      {
        line: 'S13',
        did: 'only the rows with a length above 15 are shown',
        file: {
          'Sheet1 filter': 'A1:B4',
          'Sheet1 filter column 2': 'greaterThan 15',
          'Sheet1 row 2 hidden': true,
          'Sheet1 row 3 hidden': false,
          'Sheet1 row 4 hidden': false,
          'Sheet1!D1 value': 50,
        },
      },
    ],
  },
  {
    name: 'conditions-and-sparklines',
    program: 'Excel',
    make: () =>
      workbook([
        berths,
        { edit: 'setCells', at: 'Sheet1!D1', values: [[3, -1, null, 4]] },
        {
          edit: 'setConditionalFormats',
          range: 'Sheet1!B2:B4',
          rules: [
            { when: 'value', is: 'lessThan', value: 15, look: { fill: '#FFC7CE', colour: '#9C0006' }, stop: true },
            { when: 'formula', formula: '=$A2="East"', look: { bold: true, fill: '#C6EFCE' } },
          ],
        },
        { edit: 'setSparkline', target: 'Sheet1!H1', source: 'Sheet1!D1:G1', kind: 'column' },
      ]),
    claims: [
      {
        line: 'S14',
        caps: ['SH-59'],
        did: 'two rules on the same cells and a small column chart over a gap are made. Line and win or loss charts are not compared',
        file: {
          'Sheet1!B2:B4 condition 1 kind': 'cellIs',
          'Sheet1!B2:B4 condition 1 test': 'lessThan',
          'Sheet1!B2:B4 condition 1 formula': '15',
          'Sheet1!B2:B4 condition 1 stops': true,
          'Sheet1!B2:B4 condition 1 look': '#FFC7CE #9C0006',
          'Sheet1!B2:B4 condition 2 kind': 'expression',
          'Sheet1!B2:B4 condition 2 formula': '$A2="East"',
          'Sheet1!B2:B4 condition 2 look': '#C6EFCE',
          'Sheet1!H1 sparkline': 'column of Sheet1!D1:G1',
        },
      },
    ],
  },
  {
    name: 'sensitivity',
    program: 'Excel',
    make: () =>
      workbook(
        [
          {
            edit: 'setCells',
            at: 'Sheet1!A1',
            values: [
              ['Berths', 2],
              ['Fee', 3],
              ['Income', '=B1*B2'],
            ],
          },
          {
            edit: 'setCells',
            at: 'Sheet1!D1',
            values: [
              ['=B3', 10, 20],
              [5, null, null],
              [6, null, null],
            ],
          },
        ],
        [{ edit: 'setSensitivityTable', range: 'Sheet1!D1:F3', rowInput: 'Sheet1!B1', columnInput: 'Sheet1!B2' }],
      ),
    claims: [
      {
        line: 'S15',
        did: 'a table of two inputs is worked out',
        file: {
          'Sheet1!E2 value': 50,
          'Sheet1!F2 value': 100,
          'Sheet1!E3 value': 60,
          'Sheet1!F3 value': 120,
          'Sheet1!D1 value': 6,
          'Sheet1!E2 formula kind': 'dataTable',
          'Sheet1!E2 formula range': 'E2:F3',
        },
      },
    ],
  },
]
