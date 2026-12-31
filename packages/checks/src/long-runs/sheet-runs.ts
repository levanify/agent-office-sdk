import { readWorkbook, saveSnapshot, type SheetReader, type WorkbookReader } from '@office/sheet'
import type { Cell } from '../../../sheet/src/model/cell.ts'
import type { ColumnKey, RowKey } from '../../../sheet/src/model/ids.ts'
import { calculatorOf } from '../../../sheet/src/calculator/calculate.ts'
import { atNine, calculated, openSheet } from '../../../sheet/src/changing/on-the-rich-workbook.ts'
import { structured } from '../../../sheet/src/changing/structure-edits.ts'
import { faultsIn, written } from '../../../sheet/src/file/made-file.ts'
import type { LongRun, Ran } from './frame.ts'
import { OfficeFiles } from './office-files.ts'
import {
  runStructureChain,
  runTwoOnASheet,
  runUndoChain,
  wholeNumbers,
  type SheetRan,
  type SheetStart,
} from './sheet-chains.ts'
import type { Turns } from './turns.ts'

type Runs = (turns: Turns, length: number, start: SheetStart) => SheetRan
const told = ({ wrong, made, refused, apart }: SheetRan): Ran => ({
  wrong,
  counts: { made, refused, ...(apart === undefined ? {} : { apart }) },
})
const from =
  (make: () => Uint8Array, runs: Runs) =>
  (): { readonly play: (turns: Turns, chain: { readonly length: number }) => Ran } => {
    const start = { bytes: make() }
    return { play: (turns, { length }) => told(runs(turns, length, start)) }
  }
const eachFormula = (
  { sheets }: WorkbookReader,
  see: (at: SheetReader['id'], row: RowKey, column: ColumnKey, cell: Cell) => void,
): void => {
  for (const { id, filledRows } of sheets)
    for (const [row, line] of filledRows)
      for (const [column, cell] of line) if (cell.formula !== undefined) see(id, row, column, cell)
}
function workedOut(bytes: Uint8Array, title: string): Uint8Array {
  const { book } = readWorkbook(bytes, { title, zone: 'UTC' })
  eachFormula(book, (id, row, column) => {
    book.putResult(id, row, column, { state: 'missing' })
  })
  return calculated(book)
}
const drawsLots = (book: WorkbookReader): boolean => {
  let draws = false
  eachFormula(book, (_id, _row, _column, { formula }) => {
    draws ||= formula?.parts.some((p) => typeof p === 'string' && /\bRAND/i.test(p)) === true
  })
  return draws
}
const countsOn = (book: WorkbookReader): boolean => {
  const file = openSheet(saveSnapshot(book))
  file.settle(atNine)
  return (calculatorOf(file.reader)?.loops().length ?? 0) > 0
}
const loadsInExcel = (book: WorkbookReader): boolean =>
  written(book).notes?.some((note) => note.startsWith('Excel cannot load the formula')) !== true
const office =
  (runs: Runs) =>
  (): { readonly play: (turns: Turns, chain: { readonly seed: number; readonly length: number }) => Ran } => {
    const files = new OfficeFiles('xlsx', (bytes, title): SheetStart | undefined => {
      const { book } = readWorkbook(bytes, { title, zone: 'UTC' })
      return drawsLots(book) || countsOn(book) || !loadsInExcel(book)
        ? undefined
        : { bytes: workedOut(bytes, title), faults: faultsIn(written(book).bytes) }
    })
    return {
      play: (turns, { seed, length }) => {
        const { name, opened } = files.for(seed)
        turns.say(name)
        return told(runs(turns, length, opened))
      },
    }
  }
const rich = (): Uint8Array => calculated(),
  tables = (): Uint8Array => structured().save()
export const sheetRuns = {
  'sheet-undo': {
    proves: 'A10',
    says: 'Chains of 50 edits on a rich workbook. Each saved file is checked, every copy stays the same, and undo comes back to each earlier state',
    length: 50,
    numbers: wholeNumbers(7_919),
    opens: from(rich, runUndoChain),
  },
  'sheet-structure': {
    proves: 'F02',
    says: 'Rows, columns, tables, merges, filters and sorting. Each file is saved, checked, opened and calculated again, and each edit writes only what it says',
    length: 30,
    numbers: wholeNumbers(6_113),
    opens: from(tables, runStructureChain),
  },
  'sheet-two': {
    proves: 'E03',
    says: 'Two people change one workbook at the same moment, in both orders',
    length: 30,
    numbers: wholeNumbers(7_621),
    opens: from(tables, runTwoOnASheet),
  },
  'sheet-office': {
    proves: 'F02',
    says: 'The same structural edits on public workbooks that Excel made',
    length: 15,
    numbers: wholeNumbers(4_409),
    opens: office(runStructureChain),
  },
} as const satisfies Readonly<Record<string, LongRun>>
