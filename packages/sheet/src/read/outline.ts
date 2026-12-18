import { UserText, type Refusal, type Role } from '@office/core'
import { nameForAll } from '@office/draw'
import { isHiddenDrawing } from '../file/clean-copy.ts'
import { quotedSheet } from '../model/address.ts'
import { shownValue } from '../model/cell.ts'
import { drawingsCalled, type DrawingPlace } from '../model/drawing-place.ts'
import { headingsAbove, layoutIn } from '../model/meaning.ts'
import type { Drawing } from '../model/sheet-parts.ts'
import { tableBoxes } from '../model/table-area.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { writeFormula, loadFormula } from '../calculator/formula-text.ts'
import { chartWords } from './chart-words.ts'
import { checksOf } from './checks.ts'
import { boxName, cellName, notThere, spotAt } from './places.ts'

export interface OutlineEntry { readonly place: string; readonly title: string; readonly id?: string }
export interface OutlineAsk { readonly place: string | undefined; readonly after: string | undefined; readonly limit: number; readonly role?: Role }
type Show = (drawing: Drawing) => readonly Drawing[]
const everything: Show = (drawing) => [drawing], forAll: Show = (drawing) => (isHiddenDrawing(drawing) ? [] : [{ ...drawing, name: UserText.parse(nameForAll(drawing.name)) }])
const shorter = (text: string, most = 200): string => (text.length > most ? `${text.slice(0, most)}...` : text)

export function outlineOf(book: WorkbookReader, { place, after, limit, role = 'editor' }: OutlineAsk): { readonly outline: readonly OutlineEntry[]; readonly next?: string } | Refusal {
  const show = role === 'viewer' || role === 'commenter' ? forAll : everything, spot = place === undefined ? undefined : spotAt(book, place), [drawn, other] = place === undefined || spot !== undefined ? [] : drawingsCalled(book, place).flatMap(({ sheet, drawing }) => show(drawing).map((d) => ({ sheet, drawing: d })))
  if (drawn !== undefined && other === undefined) return { outline: [{ ...ofDrawing(book, drawn), title: drawn.drawing.kind === 'chart' ? chartWords(book, drawn.drawing, true) : ofDrawing(book, drawn).title }] }
  if (place !== undefined && spot === undefined) return notThere(book, place)
  const all = spot === undefined ? [...book.sheets.flatMap((sheet) => ofSheet(book, sheet, show)), ...namesOf(book)] : [...ofSheet(book, spot.sheet, show), ...checksOf(book, spot.sheet.id).map((c) => ({ place: c.place, title: `${c.says}${c.value === undefined ? '' : ` (${c.value})`}` }))]
  const from = after === undefined ? 0 : Number(after), end = from + limit
  return { outline: all.slice(from, end), ...(end < all.length ? { next: String(end) } : {}) }
}
function ofSheet(book: WorkbookReader, sheet: SheetReader, show: Show): readonly OutlineEntry[] {
  const { rows, columns } = sheet.used, layout = layoutIn(book, sheet), { parts } = sheet, hidden = sheet.visibility === 'visible' ? '' : ', hidden', frozen = parts.protection === null ? '' : ', protected'
  const whole = { place: quotedSheet(sheet.name), id: sheet.id, title: rows === 0 ? `An empty sheet${hidden}` : `Sheet with ${rows} rows and ${columns} columns${hidden}${frozen}` }
  const blocks = layout.blocks.filter((b) => !tableBoxes(sheet).some((t) => t.box.fromRow <= b.top && t.box.toRow >= b.bottom)).slice(0, 200).map((block): OutlineEntry => {
    const label = layout.labels.filter((l) => l < block.top).at(-1), headings = Array.from({ length: Math.min(columns, 40) }, (_, i) => headingsAbove(sheet, layout, block.headings + 1, i + 1).join(' ')).filter((t) => t !== '')
    const above = label === undefined || layout.blocks.some((b) => b.top > label && b.bottom < block.top) ? '' : firstText(sheet, label)
    return { place: boxName({ sheet, whole: 'cells', box: { fromRow: block.top, toRow: block.bottom, fromColumn: 1, toColumn: Math.max(1, columns) } }), title: above === '' && headings.length === 0 ? 'Cells without headings' : shorter([above, headings.join(', ')].filter((t) => t !== '').join(': ')) }
  })
  const tables = tableBoxes(sheet).map(({ table, box }): OutlineEntry => ({ place: boxName({ sheet, box, whole: 'cells' }), id: table.id, title: shorter(`Table ${table.name}: ${table.columns.map((c) => c.name).join(', ')}`) }))
  const drawings = parts.drawings.flatMap(show).map((drawing) => ofDrawing(book, { sheet, drawing }))
  return [whole, ...blocks, ...tables, ...drawings]
}
function ofDrawing(book: WorkbookReader, { sheet, drawing }: DrawingPlace): OutlineEntry {
  const { from } = drawing.anchor, row = sheet.rows.positionOf(from.row) ?? 1, column = sheet.columns.positionOf(from.column) ?? 1
  return { place: cellName(sheet, row, column), id: drawing.id, title: drawing.kind === 'chart' ? chartWords(book, drawing, false) : `${drawing.kind === 'picture' ? 'Picture' : 'Drawing'} ${drawing.name}` }
}
function firstText(sheet: SheetReader, row: number): string {
  const key = sheet.rows.keyAt(row)
  for (const cell of (key === undefined ? undefined : sheet.cellsIn(key))?.values() ?? []) { const value = shownValue(cell); if (typeof value === 'string') return value }
  return ''
}
function namesOf(book: WorkbookReader): readonly OutlineEntry[] {
  return book.names.filter((n) => !n.hidden).flatMap((n) => {
    const sheet = n.sheet === undefined ? book.sheets[0] : book.sheet(n.sheet)
    return sheet === undefined ? [] : [{ place: n.name, title: shorter(`Name${n.sheet === undefined ? '' : ` in ${sheet.name}`}: ${writeFormula(loadFormula(n.means), { book, sheet })}`) }]
  })
}
