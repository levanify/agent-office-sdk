import { ownData } from '@office/core'
import { plainColour } from '../model/plain-colour.ts'
import { inheritedStyle } from '../model/inherited-style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { CellStyle, Colour, type Borders, type Line } from '../model/style.ts'
import { same } from '../changing/same.ts'
const readColour = ownData(Colour)
const readCellStyle = ownData(CellStyle)

const sides = ['left', 'right', 'top', 'bottom', 'diagonal'] as const
const fields = (value: object): ReadonlyMap<string, unknown> => new Map<string, unknown>(Object.entries(value))
interface Plain {
  readonly numberFormat: string
  readonly font: object
  readonly fill: string
  readonly borders: string
  readonly alignment: unknown
  readonly locked: boolean
  readonly hidden: boolean
}
export class Looks {
  readonly #gave: WorkbookReader
  readonly #came: WorkbookReader
  readonly #known = new Map<string, boolean>()
  constructor(gave: WorkbookReader, came: WorkbookReader) {
    this.#gave = gave
    this.#came = came
  }
  readonly areSame = (was: number, now: number): boolean => {
    const key = `${was}/${now}`,
      known = this.#known.get(key)
    if (known !== undefined) return known
    const made = same(this.#plain(this.#gave, this.#gave.style(was)), this.#plain(this.#came, this.#came.style(now)))
    this.#known.set(key, made)
    return made
  }
  readonly changed = (mine: CellStyle, was: number, now: number): CellStyle => {
    const before = this.#plain(this.#gave, this.#gave.style(was)),
      after = this.#plain(this.#came, this.#came.style(now)),
      next = this.#came.style(now),
      out = new Map(fields(mine))
    for (const [name, its] of fields(after))
      if (name !== 'font' && !same(fields(before).get(name), its)) out.set(name, fields(next).get(name))
    const letters = new Map(fields(mine.font)),
      lettersBefore = fields(before.font)
    for (const [name, its] of fields(after.font))
      if (!same(lettersBefore.get(name), its)) {
        letters.set(name, fields(next.font).get(name))
        if (name === 'name') letters.delete('scheme')
      }
    for (const name of lettersBefore.keys()) if (fields(after.font).get(name) === undefined) letters.delete(name)
    out.set('font', Object.fromEntries([...letters].filter(([, value]) => value !== undefined)))
    return readCellStyle(Object.fromEntries([...out].filter(([, value]) => value !== undefined)))
  }
  #plain(book: WorkbookReader, { numberFormat, font, fill, borders, alignment, locked, hidden }: CellStyle): Plain {
    const { scheme: _scheme, colour, ...letters } = font,
      ink = this.#colour(book, colour) ?? this.#colour(book, readColour({ theme: 1 }))
    return {
      numberFormat,
      font: { ...letters, colour: ink },
      fill:
        fill.pattern === 'none'
          ? 'none'
          : fill.pattern === 'solid'
            ? `solid ${this.#colour(book, fill.colour) ?? ''}`
            : `${fill.pattern} ${this.#colour(book, fill.colour) ?? ''} ${this.#colour(book, fill.back) ?? ''}`,
      borders: this.#borders(book, borders),
      alignment,
      locked,
      hidden,
    }
  }
  #colour(book: WorkbookReader, colour: Colour | undefined): string | undefined {
    return plainColour(colour, book.theme)?.toUpperCase()
  }
  #borders(book: WorkbookReader, borders: Borders): string {
    const line = (its: Line | undefined): string =>
      its === undefined || its.kind === 'none' ? '' : `${its.kind} ${this.#colour(book, its.colour) ?? '#000000'}`
    return (
      sides
        .map((side) => (side === 'diagonal' && borders.up !== true && borders.down !== true ? '' : line(borders[side])))
        .join('|') + (line(borders.diagonal) === '' ? '' : `${borders.up === true} ${borders.down === true}`)
    )
  }
}
export function styleAt(sheet: SheetReader, row: number, column: number): number {
  const r = sheet.rows.keyAt(row),
    c = sheet.columns.keyAt(column)
  return r === undefined || c === undefined ? 0 : (sheet.cell(r, c)?.style ?? inheritedStyle(sheet, r, c))
}
