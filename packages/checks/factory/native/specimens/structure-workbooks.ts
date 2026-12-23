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
    ['Total', '=SUM(B2:B4)'],
  ],
}
export const structureWorkbooks: readonly Specimen[] = [
  {
    name: 'rows-inserted',
    program: 'Excel',
    make: () =>
      workbook(
        [
          berths,
          { edit: 'setName', name: 'Lengths', means: 'Sheet1!B2:B4' },
          { edit: 'setCells', at: 'Sheet1!D1', values: [['=B5'], ['=SUM(Lengths)'], ['=$B$4*2']] },
        ],
        [{ edit: 'insertRows', before: 'Sheet1!3', values: [['Middle', 5]] }],
        [{ edit: 'insertRows', before: 'Sheet1!1', values: [['Harbour']] }],
        [{ edit: 'insertColumns', before: 'Sheet1!B:B', values: [[null], ['Kind']] }],
      ),
    claims: [
      {
        line: 'S02',
        did: 'a row is inserted inside a summed range, one at the top, and a column in the middle',
        file: {
          'Sheet1!A1 value': 'Harbour',
          'Sheet1!A4 value': 'Middle',
          'Sheet1!C4 value': 5,
          'Sheet1!B2 value': 'Kind',
          'Sheet1!C7 value': 65,
          'Sheet1!C7 formula in file': '=SUM(C3:C6)',
        },
      },
      {
        line: 'S04',
        did: 'a name, a fixed reference and formulas that point at the total follow the inserted rows and column',
        file: {
          'name Lengths': 'Sheet1!$C$3:$C$6',
          'Sheet1!E2 value': 65,
          'Sheet1!E2 formula in file': '=C7',
          'Sheet1!E3 value': 65,
          'Sheet1!E5 value': 60,
          'Sheet1!E5 formula in file': '=$C$6*2',
        },
      },
    ],
  },
  {
    name: 'rows-deleted',
    program: 'Excel',
    make: () =>
      workbook(
        [
          berths,
          { edit: 'addSheet', name: 'Other' },
          { edit: 'setCells', at: 'Other!A1', values: [['=Sheet1!B3'], ['=SUM(Sheet1!B2:B4)'], ['=Sheet1!B4']] },
        ],
        [{ edit: 'deleteRows', rows: 'Sheet1!3:3' }],
      ),
    claims: [
      {
        line: 'S03',
        did: 'a row inside a summed range is deleted, and another sheet pointed at it',
        file: {
          'Sheet1!A3 value': 'East',
          'Sheet1!B4 value': 40,
          'Sheet1!B4 formula in file': '=SUM(B2:B3)',
          'Other!A1 value': '#REF!',
          'Other!A2 value': 40,
          'Other!A3 value': 30,
          'Other!A3 formula in file': '=Sheet1!B3',
        },
      },
    ],
  },
  {
    name: 'ends-of-ranges',
    program: 'Excel',
    make: () =>
      workbook(
        [{ edit: 'setCells', at: 'Sheet1!A1', values: [[1], [2], [3], [4], ['=SUM(A2:A4)']] }],
        [{ edit: 'deleteRows', rows: 'Sheet1!4:4' }],
        [{ edit: 'insertRows', before: 'Sheet1!2', values: [[10]] }],
      ),
    claims: [
      {
        line: 'N23',
        did: 'the end of a range is deleted, then a row is inserted above its first row',
        file: { 'Sheet1!A5 formula in file': '=SUM(A3:A4)', 'Sheet1!A5 value': 5, 'Sheet1!A2 value': 10 },
      },
    ],
  },
  {
    name: 'sheets',
    program: 'Excel',
    make: () =>
      workbook(
        [
          { edit: 'renameSheet', sheet: 'Sheet1', name: "Harbour's plan" },
          { edit: 'setCells', at: "'Harbour''s plan'!A1", values: [[7]] },
          { edit: 'addSheet', name: 'Costs 2026' },
          { edit: 'setCells', at: "'Costs 2026'!A1", values: [["='Harbour''s plan'!A1*3"]] },
          { edit: 'copySheet', sheet: 'Costs 2026', name: 'Costs copy' },
          { edit: 'addSheet', name: 'Secret' },
          { edit: 'setSheetView', sheet: 'Secret', hidden: true },
        ],
        [{ edit: 'moveSheet', sheet: 'Costs copy', position: 1 }],
        [{ edit: 'renameSheet', sheet: "Harbour's plan", name: 'Plan' }],
      ),
    claims: [
      {
        line: 'S09',
        did: 'sheets are renamed, added, copied, moved and hidden while formulas point at them',
        file: {
          sheets: 'Costs copy | Plan | Costs 2026 | Secret',
          'Costs 2026!A1 value': 21,
          'Costs 2026!A1 formula in file': '=Plan!A1*3',
          'Costs copy!A1 value': 21,
          'Secret state': 'hidden',
          'Plan state': 'visible',
        },
      },
    ],
  },
  {
    name: 'names',
    program: 'Excel',
    make: () =>
      workbook([
        { edit: 'setCells', at: 'Sheet1!A1', values: [[100], [0.2], ['=A1*Rate'], ['=Twice']] },
        { edit: 'setName', name: 'Rate', means: 'Sheet1!A2' },
        { edit: 'setName', name: 'Twice', means: '=Sheet1!$A$1*2' },
      ]),
    claims: [
      {
        line: 'S10',
        caps: ['SH-37'],
        did: 'one name means a cell and another holds a formula',
        file: {
          'name Rate': 'Sheet1!$A$2',
          'name Twice': 'Sheet1!$A$1*2',
          'Sheet1!A3 value': 20,
          'Sheet1!A4 value': 200,
        },
      },
    ],
  },
  {
    name: 'single-cells',
    program: 'Excel',
    make: () =>
      workbook(
        [
          {
            edit: 'setCells',
            at: 'Sheet1!A1',
            values: [
              [1, 10, 100],
              [2, 20, 200],
              [3, 30, 300],
              ['=SUM(A1:A3)', '=B2', '=C2'],
            ],
          },
        ],
        [{ edit: 'insertCells', range: 'Sheet1!B2:B2', shift: 'down' }],
        [{ edit: 'deleteCells', range: 'Sheet1!C1:C1', shift: 'up' }],
      ),
    claims: [
      {
        line: 'S20',
        did: 'one cell is inserted in the second column and one deleted from the third',
        file: {
          'Sheet1!B3 value': 20,
          'Sheet1!B5 formula in file': '=B3',
          'Sheet1!B5 value': 20,
          'Sheet1!C1 value': 200,
          'Sheet1!C3 formula in file': '=C1',
          'Sheet1!C3 value': 200,
          'Sheet1!A4 value': 6,
        },
      },
    ],
  },
  {
    name: 'copied-and-filled',
    program: 'Excel',
    make: () =>
      workbook(
        [
          {
            edit: 'setCells',
            at: 'Sheet1!A1',
            values: [
              [1, 2, 3],
              [4, 5, 6],
              ['=A1+$B$1', '=$A2+A$1', null],
            ],
          },
        ],
        [
          { edit: 'copyCells', from: 'Sheet1!A3', to: 'Sheet1!C4' },
          { edit: 'copyCells', from: 'Sheet1!B3', to: 'Sheet1!C5' },
          { edit: 'copyCells', from: 'Sheet1!A1:C2', to: 'Sheet1!E1', swap: true },
          { edit: 'copyCells', from: 'Sheet1!A3', to: 'Sheet1!A8', what: 'values' },
          { edit: 'fillCells', range: 'Sheet1!A3:A6', direction: 'down' },
        ],
      ),
    claims: [
      {
        line: 'S19',
        did: 'formulas with fixed and moving references are copied, filled down, swapped over and pasted as values',
        file: {
          'Sheet1!C4 formula in file': '=C2+$B$1',
          'Sheet1!C4 value': 8,
          'Sheet1!C5 formula in file': '=$A4+B$1',
          'Sheet1!C5 value': 8,
          'Sheet1!E1 value': 1,
          'Sheet1!F1 value': 4,
          'Sheet1!E3 value': 3,
          'Sheet1!F3 value': 6,
          'Sheet1!A4 value': 6,
          'Sheet1!A5 value': 5,
          'Sheet1!A6 value': 8,
          'Sheet1!A8 value': 3,
          'Sheet1!A8 kind': 'number',
        },
      },
    ],
  },
]
