import { workbooks, type WorkbookEdit } from '@office/sheet'
import { convertedWorkbook, good, host, type Specimen } from '../specimen.ts'
import { cells } from './cells.ts'

function readAgain(name: string, bytes: Uint8Array): Uint8Array {
  const book = good(workbooks.importOffice(bytes, name, host()))
  try {
    return good(book.exportOffice()).bytes
  } finally {
    book.dispose()
  }
}
const day = (date: string) => ({ kind: 'date', date }) as const
const ledger: readonly WorkbookEdit[] = [
  { edit: 'addSheet', name: 'Totals' },
  cells('Sheet1!A1', [
    ['Quay', 'Ships', 'Fee', 'Since'],
    ['North', 12, 2.5, day('2024-02-29')],
    ['Caf\u00E9 \u6771\u4EAC', 8, -4, day('2026-12-31')],
  ]),
  cells('Totals!A1', [
    ['=SUM(Sheet1!B2:B3)'],
    ['=SUMPRODUCT(Sheet1!B2:B3,Sheet1!C2:C3)'],
    ['=IF(A1>10,"busy","quiet")'],
  ]),
]
const quoted: readonly WorkbookEdit[] = [
  cells('Sheet1!A1', [
    ['Quay', 'Note', 'Ships'],
    ['North, east', 'says "full"', 12],
    ['Caf\u00E9 \u6771\u4EAC', 'first\nsecond', 1234.5],
  ]),
]
function separated(kind: 'csv' | 'tsv'): Uint8Array {
  const book = workbooks.create('Specimen', host())
  try {
    good(book.edit(quoted))
    return readAgain('Notes.' + kind, good(book.exportDelimited(kind, 'Sheet1')).bytes)
  } finally {
    book.dispose()
  }
}
export const readWorkbooks: readonly Specimen[] = [
  {
    name: 'read-from-xls',
    program: 'Excel',
    make: () => readAgain('Ledger.xls', convertedWorkbook('xls', ledger)),
    claims: [
      {
        line: 'F01',
        caps: ['SH-74'],
        did: 'an XLS file that we wrote is read, and Excel calculates its formulas in the modern file',
        file: {
          sheets: 'Sheet1 | Totals',
          'Sheet1!A3 value': 'Caf\u00E9 \u6771\u4EAC',
          'Sheet1!B2 value': 12,
          'Sheet1!C3 value': -4,
          'Sheet1!D2 value': 45351,
          'Totals!A1 value': 20,
          'Totals!A1 formula in file': '=SUM(Sheet1!B2:B3)',
          'Totals!A2 value': -2,
          'Totals!A3 value': 'busy',
        },
      },
    ],
  },
  ...(['csv', 'tsv'] as const).map((kind): Specimen => ({
    name: 'read-from-' + kind,
    program: 'Excel',
    make: () => separated(kind),
    claims: [
      {
        line: 'F01',
        caps: ['SH-76'],
        did:
          kind.toUpperCase() +
          ' text that we wrote is read back with its separators, quotes and line breaks, and Excel shows it in a workbook. Excel does not open the text file itself',
        file: {
          'Sheet1!A2 value': 'North, east',
          'Sheet1!B2 value': 'says "full"',
          'Sheet1!C2 value': 12,
          'Sheet1!A3 value': 'Caf\u00E9 \u6771\u4EAC',
          'Sheet1!B3 value': 'first\nsecond',
          'Sheet1!C3 value': 1234.5,
        },
      },
    ],
  })),
]
