import { boxIn } from '../model/boxes.ts'
import { tokensIn, Unreadable } from '../calculator/formula-tokens.ts'
import { shapeOf } from '../calculator/column-formula.ts'
import { shownValue, type Cell, type Formula } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import { headingLike, layoutIn } from '../model/meaning.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { formulaText } from './cell-reply.ts'
import { CitedCells } from './cited-cells.ts'
import { cellName } from './places.ts'

export interface Check {
  readonly place: string
  readonly kind: 'error' | 'differs' | 'number_in_formula' | 'no_source'
  readonly says: string
  readonly value?: string
}
type Grid = ReadonlyMap<number, ReadonlyMap<number, Cell>>
const sortedLines = (sheet: SheetReader): Grid =>
  new Map(
    [...sheet.filledRows]
      .flatMap(([key, line]) => {
        const row = sheet.rows.positionOf(key)
        return row === undefined
          ? []
          : [
              [
                row,
                new Map(
                  [...line]
                    .flatMap(([k, cell]) => {
                      const column = sheet.columns.positionOf(k)
                      return column === undefined ? [] : [[column, cell] as const]
                    })
                    .sort(([a], [b]) => a - b),
                ),
              ] as const,
            ]
      })
      .sort(([a], [b]) => a - b),
  )
export function numbersIn(formula: Formula): readonly string[] {
  return formula.parts.flatMap((part) => {
    if (typeof part !== 'string') return []
    try {
      return tokensIn(part).flatMap((t) =>
        t.kind === 'number' && Number(t.text) !== 0 && Number(t.text) !== 1 ? [t.text] : [],
      )
    } catch (problem) {
      if (problem instanceof Unreadable) return []
      throw problem
    }
  })
}
function differing(book: WorkbookReader, sheet: SheetReader, grid: Grid): readonly Check[] {
  const shapes = new Map<string, string>(),
    found: Check[] = [],
    shapeAt = (row: number, column: number): string | undefined => {
      const key = `${row}/${column}`,
        known = shapes.get(key),
        cell = known === undefined ? grid.get(row)?.get(column) : undefined
      if (known !== undefined || cell?.formula === undefined || cell.formula.kind !== 'plain') return known
      const made = shapeOf(book, sheet, cell.formula, row, column)
      shapes.set(key, made)
      return made
    }
  for (const [row, line] of grid)
    for (const [column, cell] of line) {
      if (
        (cell.formula === undefined && typeof cell.typed !== 'number') ||
        (cell.formula !== undefined && cell.formula.kind !== 'plain')
      )
        continue
      const own = shapeAt(row, column)
      const odd = (
        [
          [0, -1, 0, 1],
          [-1, 0, 1, 0],
        ] as const
      ).find(([r, c, r2, c2]) => {
        const one = shapeAt(row + r, column + c),
          two = shapeAt(row + r2, column + c2)
        return one !== undefined && one === two && one !== own
      })
      const agrees =
        own !== undefined &&
        (
          [
            [0, -1],
            [0, 1],
            [-1, 0],
            [1, 0],
          ] as const
        ).some(([r, c]) => shapeAt(row + r, column + c) === own)
      if (odd === undefined || agrees) continue
      const sides = odd[0] === 0 ? 'left and right' : 'above and below',
        text = formulaText(book, { sheet, row, column }, cell)
      found.push({
        place: cellName(sheet, row, column),
        kind: 'differs',
        says:
          cell.formula === undefined
            ? `A typed number, where the cells ${sides} have the same formula`
            : `A formula that differs from the same one ${sides}`,
        ...(text === undefined
          ? { value: String(cell.typed === null || typeof cell.typed === 'object' ? '' : cell.typed) }
          : { value: text }),
      })
    }
  return found
}
export function checksOf(book: WorkbookReader, only?: SheetId): readonly Check[] {
  const sheets = book.sheets
      .filter((s) => only === undefined || s.id === only)
      .map((sheet) => ({ sheet, grid: sortedLines(sheet) })),
    errors: Check[] = [],
    numbers: Check[] = []
  for (const { sheet, grid } of sheets)
    for (const [row, line] of grid)
      for (const [column, cell] of line) {
        const value = shownValue(cell),
          place = cellName(sheet, row, column),
          inside = cell.formula === undefined ? [] : numbersIn(cell.formula)
        if (value !== null && typeof value === 'object')
          errors.push({ place, kind: 'error', says: 'An error', value: value.error })
        if (inside.length > 0)
          numbers.push({
            place,
            kind: 'number_in_formula',
            says: 'A number typed inside a formula',
            value: inside.join(', '),
          })
      }
  return [...errors, ...sheets.flatMap(({ sheet, grid }) => differing(book, sheet, grid)), ...numbers]
}
interface Unsourced extends Check {
  readonly sheet: SheetId
  readonly row: number
  readonly column: number
}
export function withoutSource(book: WorkbookReader, only?: SheetId): readonly Unsourced[] {
  const cited = new CitedCells(
      book,
      [...book.margin.links, ...book.margin.sources].map(({ at, id }) => [at, id]),
    ),
    found: Unsourced[] = []
  for (const sheet of book.sheets) {
    if (only !== undefined && sheet.id !== only) continue
    const { kinds } = layoutIn(book, sheet)
    const derived = (sheet.parts.pivots ?? []).flatMap((pivot) => boxIn(sheet, pivot.area) ?? [])
    for (const [row, line] of sortedLines(sheet))
      for (const [column, cell] of line) {
        const place = cellName(sheet, row, column),
          inside = cell.formula === undefined ? [] : numbersIn(cell.formula)
        if (
          cited.at(sheet, row, column).length > 0 ||
          derived.some(
            (area) => row >= area.fromRow && row <= area.toRow && column >= area.fromColumn && column <= area.toColumn,
          )
        )
          continue
        if (
          cell.formula === undefined &&
          typeof cell.typed === 'number' &&
          !(kinds.get(row) === 'heading' && headingLike(book, cell) !== 'number')
        )
          found.push({
            sheet: sheet.id,
            row,
            column,
            place,
            kind: 'no_source',
            says: 'A typed number without a source',
            value: String(cell.typed),
          })
        for (const value of inside)
          found.push({
            sheet: sheet.id,
            row,
            column,
            place,
            kind: 'number_in_formula',
            says: 'A number typed inside a formula',
            value,
          })
      }
  }
  return found
}
