import { Schema } from 'effect'
import { Amount, UserText } from '@office/core'
import type { Workbook } from '../model/open-workbook.ts'
import type { LineSize } from '../model/sheet-parts.ts'
import { writtenWorkbook } from './written-workbook.ts'

export type Change = (book: Workbook) => () => void
export const asksBesideCells = (cell: string, input: string): readonly string[] => [
  `=SUBTOTAL(109,A1:${cell})`,
  `=IF(${input}>2,SUBTOTAL(109,A1:A3),0)`,
  `=AGGREGATE(9,5,A1:B3)+${input}`,
  `=IF(${input}>2,CELL("width",B1),0)`,
  '=CELL("width",C1)',
  `=IF(CELL("format",${input})="G",1,2)`,
  `=IF(${input}>2,CELL("format",B1),"")`,
  `=IF(${input}>2,TODAY()-46000,0)`,
  `=DAY(NOW())+${cell}`,
  `=RAND()+${cell}-RAND()`,
  `=IF(${input}>2,RAND(),0)+${cell}*RAND()`,
  '=SUM(T!Rate)',
  '=T!Rate+Rate',
  '=IF(A1>2,T!Rate,Rate)',
  `=IFERROR(SUM(SEQUENCE(MAX(1,MIN(3,N(${input}))))),-1)+ROW()`,
]
const plainLine: Readonly<LineSize> = { hidden: false, level: Schema.decodeUnknownSync(Amount)(0), folded: false }
const sized = (hidden: boolean, filtered: boolean): LineSize | undefined =>
  !hidden ? undefined : { ...plainLine, hidden, ...(filtered ? { filtered } : {}) }
export function changeBeside(random: (most: number) => number): Change {
  const at = 1 + random(4),
    hide = random(2) === 0,
    filtered = random(2) === 0,
    kind = random(6),
    numberFormat = Schema.decodeUnknownSync(UserText)(['0.0', 'General', '0%'][random(3)] ?? '0')
  return (book) => {
    const [sheet] = book.sheets,
      row = sheet?.rows.keyAt(at),
      column = sheet?.columns.keyAt(at)
    if (sheet === undefined || row === undefined || column === undefined) throw new Error('S is there')
    const { id } = sheet
    if (kind === 0) {
      const was = book.putRowSize(id, row, sized(hide, filtered))
      return () => {
        book.putRowSize(id, row, was)
      }
    }
    if (kind === 1) {
      const was = book.putColumnSize(id, column, sized(hide, false))
      return () => {
        book.putColumnSize(id, column, was)
      }
    }
    if (kind === 2) {
      const was = book.putColumnSize(id, column, {
        ...plainLine,
        style: Schema.decodeUnknownSync(Amount)(book.numberOfStyle({ ...book.style(0), numberFormat })),
      })
      return () => {
        book.putColumnSize(id, column, was)
      }
    }
    if (kind === 3) {
      const was = book.putCalculation({ ...book.calculation, precisionAsShown: !book.calculation.precisionAsShown })
      return () => {
        book.putCalculation(was)
      }
    }
    if (kind === 4) {
      const merged = book.find(`S!C${at + 1}:D${at + 1}`)?.area,
        was = book.putPart(id, 'merges', hide && merged !== undefined ? [merged] : [])
      return () => {
        book.putPart(id, 'merges', was)
      }
    }
    const { names } = book,
      on = book.sheetNamed('T')?.id,
      means = ['=S!$A$1', '=T!$B$2:$B$3', '=S!$A$2*2'][random(3)] ?? '=1',
      [made] = writtenWorkbook({ sheets: { S: {}, T: {}, U: {} }, names: { Rate: means } }).names
    const local = filtered ? on : undefined,
      others = names.filter((n) => n.name !== 'Rate' || n.sheet !== local)
    book.putNames(
      made === undefined || (hide && local !== undefined)
        ? others
        : [...others, { ...made, ...(local === undefined ? {} : { sheet: local }) }],
    )
    return () => {
      book.putNames(names)
    }
  }
}
