import type { BesideCells } from '../model/beside-cells.ts'
import { boxIn } from '../model/boxes.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import type { Range } from '../values/value.ts'
import type { CellNode } from './cell-node.ts'
import { factsOf } from './facts.ts'
import type { Moment } from './today.ts'

interface Asked {
  readonly node: CellNode
  readonly ranges: readonly Range[]
  readonly sheetAt: (number: number) => SheetReader | undefined
  readonly moment: Moment | undefined
}
const hiddenRows = (sheet: SheetReader, { fromRow, toRow }: Range): string =>
  [...sheet.rowSizes]
    .flatMap(([key, { hidden, filtered }]) => {
      const row = hidden === true ? sheet.rows.positionOf(key) : undefined
      return row === undefined || row < fromRow || row > toRow
        ? []
        : [`${row - fromRow}${filtered === true ? 'f' : ''}`]
    })
    .sort()
    .join()
const spanOf = ({ sheet, fromRow, fromColumn, toRow, toColumn }: Range): string =>
  `${sheet}:${fromRow}:${fromColumn}:${toRow}:${toColumn}`
const mergedOn = (sheet: SheetReader): string =>
  sheet.parts.merges
    .map((area) => {
      const box = boxIn(sheet, area)
      return box === undefined ? '' : `${box.fromRow}:${box.fromColumn}:${box.toRow}:${box.toColumn}`
    })
    .sort()
    .join()
export const titlesOf = ({ title, sheets }: WorkbookReader): string => [title, ...sheets.map((s) => s.name)].join('|')
export function stampOf(book: WorkbookReader, kind: BesideCells, { node, ranges, sheetAt, moment }: Asked): string {
  const each = (say: (sheet: SheetReader, range: Range) => string): string =>
    ranges
      .map((range) => {
        const sheet = sheetAt(range.sheet)
        return sheet === undefined ? '' : say(sheet, range)
      })
      .join(';')
  const facts = (sheet: SheetReader, { fromRow, fromColumn }: Range) =>
    factsOf(book, sheet, fromRow, fromColumn, () => undefined)
  switch (kind) {
    case 'currency region':
      return book.calculation.currencyRegion ?? 'US'
    case 'character set':
      return book.calculation.characterSet ?? 'windows-1252'
    case 'day':
      return `${moment?.serial}`
    case 'draws':
      return `${book.calculation.random}`
    case 'names':
      return titlesOf(book)
    case 'places':
      return `${node.at.sheet}:${node.at.row}:${node.at.column} ${ranges.map(spanOf).join(' ')}`
    case 'merges': {
      const sheet = sheetAt(node.at.sheet)
      return sheet === undefined ? '' : mergedOn(sheet)
    }
    case 'rows shown':
      return each(hiddenRows)
    case 'widths':
      return each((sheet, range) => `${facts(sheet, range).columnWidth}`)
    case 'looks':
      return each((sheet, range) => {
        const { format, locked } = facts(sheet, range)
        return `${format} ${locked}`
      })
  }
}
