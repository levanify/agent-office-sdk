import { shownValue } from '../model/cell.ts'
import { headingsAbove, labelOf, layoutIn } from '../model/meaning.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'

export interface Line {
  readonly sheet: SheetReader
  readonly row: number
  readonly label: string
  readonly numbers: ReadonlyMap<number, number>
}
const plain = (label: string): string =>
  label
    .toLowerCase()
    .replaceAll(/[’']s?\b/g, '')
    .replaceAll(/\([^()]*\)|[*:]/g, ' ')
    .replaceAll(/\s+/g, ' ')
    .trim()
export function linesOn(sheet: SheetReader): readonly Line[] {
  return [...sheet.filledRows]
    .flatMap(([key, cells]): readonly Line[] => {
      const row = sheet.rows.positionOf(key),
        numbers = new Map<number, number>()
      if (row === undefined) return []
      for (const [columnKey, cell] of cells) {
        const value = shownValue(cell),
          column = sheet.columns.positionOf(columnKey)
        if (typeof value === 'number' && column !== undefined) numbers.set(column, value)
      }
      const label = numbers.size === 0 ? undefined : labelOf(sheet, row)
      return label === undefined ? [] : [{ sheet, row, label: plain(label), numbers }]
    })
    .sort((a, b) => a.row - b.row)
}
export interface Compared {
  readonly column: number
  readonly one: number
  readonly other: number
}
const periods = (book: WorkbookReader, { sheet, row, numbers }: Line): ReadonlyMap<string, number> => {
  const layout = layoutIn(book, sheet)
  return new Map(
    [...numbers.keys()].flatMap((column) => {
      const said = headingsAbove(sheet, layout, row, column).join(' ')
      return said === '' ? [] : [[said, column] as const]
    }),
  )
}
export function sideBySide(book: WorkbookReader, one: Line, others: readonly Line[]): readonly Compared[] {
  const matched = others.map((other) => {
    if (other.sheet === one.sheet) return (column: number) => other.numbers.get(column)
    const here = periods(book, one),
      there = periods(book, other),
      byColumn = new Map(
        [...here].flatMap(([said, column]) => {
          const at = there.get(said)
          return at === undefined ? [] : [[column, at] as const]
        }),
      )
    return byColumn.size >= 2
      ? (column: number) => other.numbers.get(byColumn.get(column) ?? 0)
      : (column: number) => (here.size >= 2 && there.size >= 2 ? undefined : other.numbers.get(column))
  })
  return [...one.numbers]
    .flatMap(([column, value]): readonly Compared[] => {
      const found = matched.map((at) => at(column))
      return found.includes(undefined)
        ? []
        : [{ column, one: value, other: found.reduce<number>((sum, n) => sum + (n ?? 0), 0) }]
    })
    .sort((a, b) => a.column - b.column)
}
