import { NumberFormats, type FontBook, type FontKey, type TextRun } from '@office/draw'
import { plainColour } from '../model/plain-colour.ts'
import type { Cell, FontChange } from '../model/cell.ts'
import type { CellStyle, Colour, Font } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { digitPixels } from '../model/column-width.ts'

export interface CellLook {
  readonly style: CellStyle
  readonly font: FontKey
  readonly size: number
  readonly colour: string
  readonly run: Omit<TextRun, 'text'>
  readonly line: number
  readonly digit: number
}
const dots = 96 / 72

export class CellLooks {
  readonly fonts: FontBook
  readonly formats: NumberFormats
  readonly step: number
  readonly #book: WorkbookReader
  readonly #sheet: SheetReader
  readonly #looks = new Map<CellStyle, CellLook>()
  readonly #digits = new Map<string, number>()
  constructor(book: WorkbookReader, sheet: SheetReader, fonts: FontBook) {
    this.#book = book
    this.#sheet = sheet
    this.fonts = fonts
    this.formats = new NumberFormats({ date1904: book.calculation.date1904 })
    const { name: family, size } = book.style(0).font
    this.step = Math.round(fonts.width(' ', { family, bold: false, italic: false }) * Math.round(size * dots)) / dots
  }
  readonly changed = (): void => { if (this.#looks.size > 20_000) this.#looks.clear() }
  readonly colour = (colour: Colour | undefined): string | undefined => {
    const found = plainColour(colour, this.#book.theme)
    return found === undefined ? undefined : found.startsWith('#') ? found : `#${found}`
  }
  readonly styleOf = (row: number, column: number, cell: Cell | undefined): CellStyle => {
    if (cell !== undefined) return this.#book.style(cell.style)
    const r = this.#sheet.rows.keyAt(row), c = this.#sheet.columns.keyAt(column)
    return this.#book.style((r === undefined ? undefined : this.#sheet.rowSizes.get(r)?.style) ?? (c === undefined ? undefined : this.#sheet.columnSizes.get(c)?.style) ?? 0)
  }
  readonly look = (style: CellStyle): CellLook => {
    const known = this.#looks.get(style)
    if (known !== undefined) return known
    const { font: own } = style, { name: family, bold, italic, raised } = own, font = { family, bold, italic }, colour = this.colour(own.colour) ?? '#000000'
    const run = { font, colour, ...sizeOf(own.size, raised), underline: own.underline === 'none' ? undefined : own.underline.startsWith('double') ? 'double' as const : 'single' as const, strike: own.strike ? 'single' as const : undefined }
    const made = { style, font, size: own.size, colour, run, line: this.lineHeight(font, own.size), digit: this.digitOf(own) }
    this.#looks.set(style, made)
    return made
  }
  readonly changedRun = (look: CellLook, change: FontChange | undefined): Omit<TextRun, 'text'> => {
    if (change === undefined) return look.run
    const font = { family: change.name ?? look.font.family, bold: change.bold ?? look.font.bold, italic: change.italic ?? look.font.italic }
    const underline = change.underline === undefined ? look.run.underline : change.underline === 'none' ? undefined : change.underline
    return { font, colour: change.colour ?? look.colour, underline, strike: change.strike === undefined ? look.run.strike : change.strike ? 'single' : undefined, ...sizeOf(change.size ?? look.size, change.raised ?? 'none') }
  }
  readonly digitOf = ({ name: family, size, bold, italic }: Font): number => {
    const key = `${family}|${size}|${String(bold)}${String(italic)}`, known = this.#digits.get(key)
    if (known !== undefined) return known
    const digit = digitPixels(size, this.fonts.width('0', { family, bold, italic }))
    this.#digits.set(key, digit)
    return digit
  }
  readonly lineHeight = (font: FontKey, size: number): number => {
    const { ascent, descent } = this.fonts.face(font).metrics, em = Math.round(size * dots)
    return (Math.round(ascent * em) + Math.round(descent * em) + 2) / dots
  }
}
const sizeOf = (size: number, raised: 'none' | 'superscript' | 'subscript'): Pick<TextRun, 'size' | 'raise'> => ({ size, ...(raised === 'none' ? {} : { raise: raised === 'superscript' ? 0.33 : -0.14 }) })
