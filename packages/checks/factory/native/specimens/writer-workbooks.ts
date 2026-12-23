import type { WorkbookEdit } from '@office/sheet'
import type { OtherEnding } from '../programs.data.ts'
import { convertedWorkbook, keyed, lockedWorkbook, type Specimen, workbook, workbookCopy } from '../specimen.ts'
import { cells, yellow } from './cells.ts'

const harbour: readonly (readonly WorkbookEdit[])[] = [
  [
    { edit: 'addSheet', name: 'Totals' },
    cells('Sheet1!A1', [
      ['Quay', 'Ships', 'Fee', 'Income', 'Since'],
      ['North', 12, 2.5, '=B2*C2', { kind: 'date', date: '2024-02-29' }],
      ['South', 30, 1.25, '=B3*C3', { kind: 'date', date: '2026-12-31' }],
      ['Caf\u00E9 \u6771\u4EAC', 8, -4, '=B4*C4', null],
    ]),
  ],
  [
    cells('Totals!A1', [
      ['Ships', '=SUM(Sheet1!B2:B4)'],
      ['Income', '=SUM(Sheet1!D2:D4)'],
      ['Busy', '=IF(B1>40,"yes","no")'],
      ['Average', '=ROUND(AVERAGE(Sheet1!B2:B4),2)'],
      ['Quay', '=INDEX(Sheet1!A2:A4,MATCH(30,Sheet1!B2:B4,0))'],
      ['Nothing', '=1/0'],
    ]),
    { edit: 'setStyle', range: 'Sheet1!A1:E1', font: { bold: true }, fill: yellow },
    { edit: 'setStyle', range: 'Sheet1!D2:D4', numberFormat: '#,##0.00' },
    { edit: 'setStyle', range: 'Sheet1!E2:E3', numberFormat: 'yyyy-mm-dd' },
    { edit: 'setSize', columns: 'Sheet1!E:E', size: 100 },
    { edit: 'mergeCells', range: 'Totals!A8:B8', how: 'merge' },
  ],
]
const live = {
  'Sheet1!A4 shown': 'Caf\u00E9 \u6771\u4EAC',
  'Sheet1!D2 shown': '30.00',
  'Sheet1!D4 shown': '-32.00',
  'Sheet1!E2 shown': '2024-02-29',
  'Sheet1!E3 shown': '2026-12-31',
  'Totals!B1 shown': '50',
  'Totals!B2 shown': '35.5',
  'Totals!B3 shown': 'yes',
  'Totals!B4 shown': '16.67',
  'Totals!B5 shown': 'South',
  'Totals!B6 shown': '#DIV/0!',
}
const plain = {
    'Sheet1!D2 formula in file': '=B2*C2',
    'Totals!B1 formula in file': '=SUM(Sheet1!B2:B4)',
  },
  formulas = { ...plain, 'Totals!B5 formula in file': '=INDEX(Sheet1!A2:A4,MATCH(30,Sheet1!B2:B4,0))' },
  valued = { ...plain, 'Totals!B5 formula in file': '(not there)', 'Totals!B5 value': 'South' }
interface Written {
  readonly name: string
  readonly cap?: string
  readonly did: string
  readonly make: () => Uint8Array
  readonly ending?: OtherEnding
  readonly password?: string
}
const written = ({ did, cap, ...rest }: Written): Specimen => ({
  ...rest,
  program: 'Excel',
  claims: [
    {
      line: 'F01',
      caps: cap === undefined ? [] : [cap],
      did,
      live,
      ...(cap === undefined ? {} : { file: rest.ending === 'xls' || rest.ending === 'xlsb' ? valued : formulas }),
    },
  ],
})
const limits = {
  xls: ', and the lookup formula leaves as its text. Losses, warnings and styles are not compared',
  xlsb: ', and the lookup formula leaves as its text. Styles are not compared',
  ods: '. Styles are not compared',
} as const
const secret = 'Z\u00FCrich \u6771\u4EAC 7!',
  locked = await lockedWorkbook(keyed('Harbour.xlsx', secret), ...harbour)

export const writerWorkbooks: readonly Specimen[] = [
  written({
    name: 'harbour-full',
    cap: 'SH-73',
    did: 'a workbook is given out in full, and parts that we do not know are not compared',
    make: () => workbook(...harbour),
  }),
  written({ name: 'harbour-clean', did: 'a clean copy of a workbook', make: () => workbookCopy('clean', ...harbour) }),
  written({
    name: 'harbour-numbers',
    did: 'a copy of a workbook with only its numbers',
    make: () => workbookCopy('numbers', ...harbour),
  }),
  written({
    name: 'harbour-locked',
    did: 'a workbook with a password. It is not handed to Excel, because nobody gives a password to Office',
    password: secret,
    make: () => locked,
  }),
  ...(
    [
      ['xls', 'SH-75'],
      ['xlsb', 'SH-78'],
      ['ods', 'SH-79'],
    ] as const
  ).map(([ending, cap]) =>
    written({
      name: 'harbour-as-' + ending,
      cap,
      did: 'a workbook is given out as ' + ending.toUpperCase() + limits[ending],
      ending,
      make: () => convertedWorkbook(ending, ...harbour),
    }),
  ),
]
