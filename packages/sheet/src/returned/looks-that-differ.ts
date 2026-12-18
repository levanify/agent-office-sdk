import { plainColour } from '../file/colours.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { CellStyle, Colour, type Borders, type Line } from '../model/style.ts'
import { same } from '../changing/same.ts'

const sides = ['left', 'right', 'top', 'bottom', 'diagonal'] as const
const fields = (value: object): ReadonlyMap<string, unknown> => new Map<string, unknown>(Object.entries(value))
export class Looks {
  readonly #gave: WorkbookReader
  readonly #came: WorkbookReader
  readonly #known = new Map<string, boolean>()
  constructor(gave: WorkbookReader, came: WorkbookReader) { this.#gave = gave; this.#came = came }
  readonly areSame = (was: number, now: number): boolean => {
    const key = `${was}/${now}`, known = this.#known.get(key)
    if (known !== undefined) return known
    const made = same(this.#plain(this.#gave, this.#gave.style(was)), this.#plain(this.#came, this.#came.style(now)))
    this.#known.set(key, made)
    return made
  }
  readonly changed = (mine: CellStyle, was: number, now: number): CellStyle => {
    const before = this.#plain(this.#gave, this.#gave.style(was)), after = this.#plain(this.#came, this.#came.style(now)), next = this.#came.style(now), out = new Map(fields(mine))
    for (const [name, its] of after) {
      if (same(before.get(name), its)) continue
      const value = fields(next).get(name), old = before.get(name), here = out.get(name)
      out.set(name, name === 'font' && typeof value === 'object' && value !== null && typeof here === 'object' && here !== null && its instanceof Map && old instanceof Map ? Object.fromEntries([...fields(here), ...[...fields(value)].filter(([part]) => !same(old.get(part), its.get(part)))]) : value)
    }
    return CellStyle.parse(Object.fromEntries([...out].filter(([, value]) => value !== undefined)))
  }
  #plain(book: WorkbookReader, { numberFormat, font, fill, borders, alignment, locked, hidden }: CellStyle): ReadonlyMap<string, unknown> {
    const { scheme: _scheme, colour, ...letters } = font, ink = this.#colour(book, colour) ?? this.#colour(book, Colour.parse({ theme: 1 }))
    return new Map<string, unknown>([
      ['numberFormat', numberFormat], ['font', new Map<string, unknown>([...fields(letters), ['colour', ink]])], ['fill', fill.pattern === 'none' ? 'none' : fill.pattern === 'solid' ? `solid ${this.#colour(book, fill.colour) ?? ''}` : `${fill.pattern} ${this.#colour(book, fill.colour) ?? ''} ${this.#colour(book, fill.back) ?? ''}`],
      ['borders', this.#borders(book, borders)], ['alignment', alignment], ['locked', locked], ['hidden', hidden],
    ])
  }
  #colour(book: WorkbookReader, colour: Colour | undefined): string | undefined { return plainColour(colour, book.theme)?.toUpperCase() }
  #borders(book: WorkbookReader, borders: Borders): string {
    const line = (its: Line | undefined): string => (its === undefined || its.kind === 'none' ? '' : `${its.kind} ${this.#colour(book, its.colour) ?? '#000000'}`)
    return sides.map((side) => (side === 'diagonal' && borders.up !== true && borders.down !== true ? '' : line(borders[side]))).join('|') + (line(borders.diagonal) === '' ? '' : `${borders.up === true} ${borders.down === true}`)
  }
}
export function styleAt(sheet: SheetReader, row: number, column: number): number {
  const r = sheet.rows.keyAt(row), c = sheet.columns.keyAt(column)
  return r === undefined || c === undefined ? 0 : sheet.cell(r, c)?.style ?? inheritedStyle(sheet, r, c)
}
