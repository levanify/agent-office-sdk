import { Schema } from 'effect'
import { Address, Amount, ArtifactId, isRefusal, type LinkedRange, type Refusal } from '@office/core'
import { workbooks, type WorkbookEdit } from '@office/sheet'

export const host = () => {
  let next = 0
  return {
    context: () => ({
      now: '2026-12-19T09:00:00.000Z',
      author: 'local',
      ids: { next: () => `place${++next}` },
      linked: () => undefined,
      upload: () => undefined,
    }),
  }
}
export function success<T>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(value.message)
  return value
}

export const valuesOf = (book: ReturnType<typeof workbooks.create>, address: string) =>
  success(success(book.range(address)).read()).cells.map((line) => line.map((cell) => cell.value))

export const threeRowsOfTwo: readonly WorkbookEdit[] = [
  {
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      [1, 2],
      [3, 4],
      [5, 6],
    ],
  },
]

export const arraysOfRows: readonly WorkbookEdit[] = [
  { edit: 'setCells', at: 'Sheet1!D1', values: [['=EXPAND(CHOOSEROWS(CHOOSECOLS(A1:B3,2,1),-1,1),3,2,0)']] },
  { edit: 'setCells', at: 'Sheet1!G1', values: [['=WRAPCOLS(TOCOL(WRAPROWS(B1:B3,2,0)),2)']] },
]

export const linkedDashboard: readonly WorkbookEdit[] = [
  {
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      ['Region', 'Quarter', 'Sales', 'Cost'],
      ['North', 'Q1', 12, 8],
      ['North', 'Q2', 14, 9],
      ['South', 'Q1', 10, 7],
      ['South', 'Q2', 15, 10],
    ],
  },
  { edit: 'setTable', name: 'Deals', range: 'Sheet1!A1:D5' },
  { edit: 'setPivot', at: 'Sheet1!F1', source: 'Deals', rows: 'Region', columns: 'Quarter', values: 'Sales' },
  {
    edit: 'setPivot',
    at: 'Sheet1!K1',
    source: 'Deals',
    rows: 'Region',
    columns: 'Quarter',
    values: 'Sales',
    aggregate: 'count',
    filtersFrom: 'Sheet1!F1',
  },
  { edit: 'addChart', on: 'Sheet1!F8', kind: 'column', name: 'Trend', data: { range: 'Sheet1!F2:H4' } },
  { edit: 'setPivot', at: 'Sheet1!F1', chart: 'Sheet1!Trend' },
]

export const marginOfNorth: readonly WorkbookEdit[] = [
  {
    edit: 'setPivot',
    at: 'Sheet1!F1',
    filter: { field: 'Region', members: ['North'] },
    expression: { name: 'Margin', formula: '([Sales]-[Cost])/[Sales]', scope: 'group' },
  },
]

export const fourCells: readonly WorkbookEdit[] = [
  {
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      [1, 2],
      [3, 4],
    ],
  },
]

export const grossSales: readonly WorkbookEdit[] = [
  {
    edit: 'setName',
    name: 'AO_Sales_Gross_v1',
    means: '=ROUND(price*units,2)',
    signature: {
      package: 'Sales',
      version: 1,
      parameters: [
        { name: 'price', type: 'number' },
        { name: 'units', type: 'number' },
      ],
      returns: 'number',
    },
  },
]

export const salesByRegion: readonly WorkbookEdit[] = [
  {
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      ['West', 2],
      ['East', 1],
      ['West', 1],
    ],
  },
  {
    edit: 'setCells',
    at: 'Sheet1!D1',
    values: [['=QUERY(A1:B3,"select A,sum(B) group by A order by sum(B) desc")', null, '=AO_Sales_Gross_v1(7.25,E1)']],
  },
]

export const namedPrices: readonly WorkbookEdit[] = [
  {
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      [1, 10, 20, 30, '=B1+SUM(Prices)'],
      [2, 11, 21, 31, '=B2'],
    ],
  },
  { edit: 'setName', name: 'Prices', means: 'Sheet1!C1:D1' },
]

export const mergedWithRule: readonly WorkbookEdit[] = [
  { edit: 'mergeCells', range: 'Sheet1!B2:C2', how: 'merge' },
  {
    edit: 'setInputRule',
    range: 'Sheet1!B3:B6',
    rule: { allow: 'list', from: ['Actual', 'Forecast'] },
    whenWrong: { do: 'stop', text: 'Choose Actual or Forecast' },
  },
]

export const sparseWords: readonly WorkbookEdit[] = [
  { edit: 'setCells', at: 'Sheet1!A1', values: [['West', '=IF(A1="West",0.25,0.5)']] },
  { edit: 'setStyle', range: 'Sheet1!B1', numberFormat: '0%' },
  { edit: 'setCells', at: 'Sheet1!B999999', values: [['WEST']] },
]

export const twoShapes: readonly WorkbookEdit[] = [
  { edit: 'addShape', at: 'Sheet1!B2', name: 'Start', kind: 'rect', text: 'Open', width: 80, height: 36 },
  { edit: 'addShape', at: 'Sheet1!H7', name: 'Finish', kind: 'ellipse', text: 'Shipped', width: 100, height: 60 },
]

export const redPicture = new Uint8Array(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAIAAADwyuo0AAAAEUlEQVR42mP4z8AARwzIHAA30QP93lYYrgAAAABJRU5ErkJggg==',
    'base64',
  ),
)
export const blackPicture = new Uint8Array(
  Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64'),
)

export const oneNumber = (artifact: string, address: string, latest: number, old: boolean): LinkedRange => ({
  artifact: Schema.decodeUnknownSync(ArtifactId)(artifact),
  address: Schema.decodeUnknownSync(Address)(address),
  revision: latest,
  mark: 'stamp' + latest,
  old,
  rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(latest) }]],
  shown: [[String(latest)]],
  format: undefined,
})
