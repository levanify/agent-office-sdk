import type { Slow } from '@office/draw/editor'
import { addAll } from '../model/extremes.ts'
import { NumberFormats } from '@office/draw'
import type { RawEdit } from '@office/core'
import { columnLetters, quotedSheet } from '../model/address.ts'
import { shownValue } from '../model/cell.ts'
import type { SheetId } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { readingAt, wordsSeen } from './cell-words.ts'
import { setCells } from './raw-edits.ts'
import type { Spot } from './states/choosing.ts'
import { readTyped } from '../changing/typed-text.ts'

export interface Wanted {
  readonly text: string
  readonly inside: 'shown' | 'typed'
  readonly sameCase: boolean
  readonly wholeCell: boolean
}
export interface Match {
  readonly sheet: SheetId
  readonly at: Spot
  readonly shown: string
  readonly typed: string
}
export interface Matches {
  readonly list: readonly Match[]
  readonly count: number
}
export const mostMatches = 5_000

export function fitsWanted(said: string, { text, sameCase, wholeCell }: Wanted): boolean {
  const a = sameCase ? said : said.toLowerCase(),
    b = sameCase ? text : text.toLowerCase()
  return wholeCell ? a === b : a.includes(b)
}
export function matchFrom(
  matches: readonly Match[],
  sheets: readonly SheetId[],
  from: { readonly sheet: SheetId; readonly at: Spot },
  way: 1 | -1,
): number {
  const order = ({ sheet, at }: typeof from): readonly number[] => [sheets.indexOf(sheet), at.row, at.column],
    here = order(from)
  const side = (match: Match): number => {
    const there = order(match),
      differs = there.findIndex((n, i) => n !== here[i])
    return differs < 0 ? 0 : Math.sign((there[differs] ?? 0) - (here[differs] ?? 0))
  }
  const found = way === 1 ? matches.findIndex((m) => side(m) > 0) : matches.findLastIndex((m) => side(m) < 0)
  return found >= 0 ? found : way === 1 ? 0 : Math.max(0, matches.length - 1)
}
export function replaced(said: string, { text, sameCase, wholeCell }: Wanted, by: string): string {
  if (wholeCell) return by
  const from = sameCase ? said : said.toLowerCase(),
    look = sameCase ? text : text.toLowerCase(),
    parts: string[] = []
  let at = 0
  for (let next = from.indexOf(look); next >= 0 && look !== ''; next = from.indexOf(look, at)) {
    parts.push(said.slice(at, next), by)
    at = next + look.length
  }
  return parts.join('') + said.slice(at)
}
export function* findIn(book: WorkbookReader, sheets: readonly SheetReader[], wanted: Wanted): Slow<Matches> {
  const list: Match[] = [],
    formats = new NumberFormats({ date1904: book.calculation.date1904 })
  let count = 0,
    steps = 0
  for (const sheet of sheets) {
    const found: Match[] = []
    for (const [rowKey, cells] of sheet.filledRows)
      for (const [columnKey, cell] of cells) {
        if (++steps % 300 === 0) yield undefined
        const value = shownValue(cell),
          row = sheet.rows.positionOf(rowKey),
          column = sheet.columns.positionOf(columnKey)
        if (row === undefined || column === undefined || (value === null && cell.formula === undefined)) continue
        const at = { row, column },
          shown =
            value === null
              ? ''
              : typeof value === 'object'
                ? value.error
                : formats.show(value, book.style(cell.style).numberFormat).text,
          typed = wanted.inside === 'typed' ? (wordsSeen(book, sheet, at) ?? shown) : shown
        if (!fitsWanted(typed, wanted)) continue
        count++
        if (list.length + found.length < mostMatches) found.push({ sheet: sheet.id, at, shown, typed })
      }
    addAll(
      list,
      found.sort((a, b) => (a.at.row === b.at.row ? a.at.column - b.at.column : a.at.row - b.at.row)),
    )
  }
  return { list, count }
}
export function replacing(
  book: WorkbookReader,
  matches: readonly Match[],
  wanted: Wanted,
  by: string,
): readonly RawEdit[] {
  return matches.flatMap(({ sheet: id, at }) => {
    const sheet = book.sheet(id),
      said = sheet === undefined ? undefined : wordsSeen(book, sheet, at)
    if (sheet === undefined || said === undefined || !fitsWanted(said, wanted)) return []
    return [
      setCells(`${quotedSheet(sheet.name)}!${columnLetters(at.column)}${at.row}`, [
        [readTyped(replaced(said, wanted, by), readingAt(book, sheet, at)).value],
      ]),
    ]
  })
}
