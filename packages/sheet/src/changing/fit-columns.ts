import { cosine, NumberFormats, sine, standInFor } from '@office/draw'
import { pictureIn, shownValue, type Cell, type FontChange } from '../model/cell.ts'
import type { ColumnKey } from '../model/ids.ts'
import type { Font } from '../model/style.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { faces, letters } from './fit-advances.data.ts'
import { widthOfPoints } from './line-sizes.ts'

const indices: ReadonlyMap<string, number> = new Map(Array.from(letters, (letter, offset) => [letter, offset]))
const dots = 96 / 72
const fallback = (letter: string) => (/[\p{M}\p{Cf}]/u.test(letter) ? 0 : letter >= '\u2e80' ? 1 : 0.6)
function measured(name: string, bold: boolean, italic: boolean, size: number) {
  const id = standInFor(name).family + (bold ? '|b' : '|') + (italic ? 'i' : '')
  const face = faces.get(id)
  if (face === undefined) throw new Error('No worksheet measurements for ' + id)
  const em = size * dots,
    rounded = Math.round(em)
  const height = Math.round(face.ascent * rounded) + Math.round(face.descent * rounded) + 2
  const width = (letter: string): number => {
    const at = indices.get(letter),
      units = at === undefined ? undefined : face.widths[at]
    return em * (units === undefined ? fallback(letter) : units / face.unitsPerEm)
  }
  return { height, width }
}

function measureCells(book: WorkbookReader, zeros: boolean) {
  const formats = new NumberFormats({ date1904: book.calculation.date1904 })
  const cache = new Map<string, ReturnType<typeof measured>>()
  const metrics = (font: Font, change?: FontChange) => {
    const name = change?.name ?? font.name,
      bold = change?.bold ?? font.bold,
      italic = change?.italic ?? font.italic,
      size = change?.size ?? font.size
    const key = name + (bold ? '|b' : '|') + (italic ? 'i' : '') + size
    const known = cache.get(key)
    if (known !== undefined) return known
    const next = measured(name, bold, italic, size)
    if (cache.size < 20_000) cache.set(key, next)
    return next
  }
  const normal = book.style(0).font
  const step = Math.round(measured(normal.name, false, false, Math.round(normal.size * dots) / dots).width(' ')) * 3
  return (cell: Cell) => {
    const value = shownValue(cell)
    if (value === null || value === '' || (value === 0 && !zeros)) return 0
    const { font, alignment, numberFormat } = book.style(cell.style)
    const { turn, across, down } = alignment
    const text = typeof value === 'string'
    const wrap =
      text &&
      (alignment.wrap ||
        across === 'justify' ||
        across === 'distributed' ||
        down === 'justify' ||
        down === 'distributed')
    const base = metrics(font)
    let line = 0,
      height = base.height,
      widest = 0,
      stacked = 0,
      total = 0,
      screen = 0
    const add = (content: string, change?: FontChange) => {
      const run = change === undefined ? base : metrics(font, change)
      for (const letter of content) {
        if (letter === '\n' || letter === '\r') {
          if (wrap) {
            widest = Math.max(widest, line)
            total += height
            line = 0
            height = base.height
          }
          continue
        }
        const width = run.width(letter)
        line += width
        screen += Math.round(width)
        height = Math.max(height, run.height)
        stacked = Math.max(stacked, width)
      }
    }
    if (text && cell.rich !== undefined && cell.formula === undefined) {
      for (const run of cell.rich) add(run.text.replaceAll('\r\n', '\n'), run.font)
    } else if (typeof value === 'object') add(pictureIn(cell) === undefined ? value.error : '')
    else {
      const shown = formats.show(value, numberFormat)
      let start = 0
      for (const { at, like } of shown.skips) {
        add(shown.text.slice(start, at))
        add(like)
        start = at + 1
      }
      add(shown.text.slice(start).replaceAll('\r\n', '\n'))
    }
    widest = Math.max(widest, line)
    if (widest === 0) return 0
    const degrees = turn > 90 ? 90 - turn : turn
    const extent =
      turn === 255
        ? stacked
        : turn === 0
          ? text
            ? widest
            : Math.max(screen, widest)
          : widest * Math.abs(cosine(degrees)) + (total + height) * Math.abs(sine(degrees))
    const indent =
      across === 'distributed'
        ? 2
        : across === 'left' || across === 'right' || (across === 'general' && (text || typeof value === 'number'))
          ? 1
          : 0
    return Math.ceil(extent - 1e-9) + step * alignment.indent * indent + 5
  }
}

export function fittedColumns(
  book: WorkbookReader,
  sheet: SheetReader,
  columns: readonly ColumnKey[],
): ReadonlyMap<number, number> {
  const measure = measureCells(book, sheet.parts.view.zeros)
  const merged = new Set(
    sheet.parts.merges
      .filter((area) => area.fromColumn !== area.toColumn)
      .map((area) => `${area.fromRow}/${area.fromColumn}`),
  )
  const selected = new Set(columns),
    widths = new Map<number, number>()
  for (const [row, line] of sheet.filledRows) {
    if (sheet.rowSizes.get(row)?.hidden === true) continue
    for (const column of line.size < selected.size ? line.keys() : selected) {
      if (!selected.has(column) || (merged.size > 0 && merged.has(`${row}/${column}`))) continue
      const cell = line.get(column)
      if (cell === undefined) continue
      const pixels = measure(cell)
      if (pixels > (widths.get(column) ?? 0)) widths.set(column, pixels)
    }
  }
  for (const [key, pixels] of widths) widths.set(key, Math.min(255, widthOfPoints(book, pixels / dots)))
  return widths
}
