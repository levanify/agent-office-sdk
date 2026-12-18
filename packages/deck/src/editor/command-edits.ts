import type { RawEdit } from '@office/core'
import { addressOfCells, boxOfCells, tableSize, type CellBox } from './chosen-cells.ts'
import type { DeckView } from './deck-view.ts'
import type { TextLook } from './look.ts'
import type { ShapeSpot } from './page-drawings.ts'
import { deleteTableColumns, deleteTableRows, insertTableColumns, insertTableRows, setParagraphStyle, setTableCells, setTextStyle, type Align, arrangeShapes } from './raw-edits.ts'

type Style = Readonly<Record<string, unknown>>
export const isInside = (spot: ShapeSpot, groups: readonly string[]): boolean => spot.groups.some((g) => groups.includes(g))
export function writable(view: DeckView): readonly ShapeSpot[] {
  const { shapes } = view.choice
  return view.page?.spots.filter((s) => (shapes.includes(s.id) || isInside(s, shapes)) && s.writes && s.drawn?.text !== undefined) ?? []
}
const tables = (view: DeckView): readonly ShapeSpot[] => view.chosen.filter((s) => s.kind === 'table')
export const cellBox = (view: DeckView): CellBox | undefined => { const [id] = view.choice.shapes; return id === undefined ? undefined : boxOfCells(view.elementOf(id), view.choice.cells) }
function everywhere(view: DeckView, part: 'text' | 'paragraph', style: Style): readonly RawEdit[] {
  const box = cellBox(view), [id] = view.choice.shapes
  if (box !== undefined && id !== undefined) return [setTableCells(view.addressOf(id), addressOfCells(box), { style: { [part]: style } })]
  const make = part === 'text' ? setTextStyle : setParagraphStyle
  return [...writable(view).map((s) => make(view.addressOf(s.id), style)), ...tables(view).map((s) => setTableCells(view.addressOf(s.id), 'all', { style: { [part]: style } }))]
}
export function restyle(view: DeckView, style: Style, look: Partial<TextLook>, says: string): void {
  if (view.writing !== undefined) { view.writing.restyle(style, look, says); return }
  view.edit(everywhere(view, 'text', style), says)
}
export function reparagraph(view: DeckView, style: Style, says: string): void {
  const { writing } = view
  writing?.writer.settle()
  view.edit(writing === undefined ? everywhere(view, 'paragraph', style) : [setParagraphStyle(writing.at, style, writing.part)], says)
}
export function relevel(view: DeckView, by: 1 | -1): void {
  if (view.writing !== undefined) { view.writing.level(by); return }
  const level = view.look.text?.level ?? 1, next = Math.max(1, Math.min(9, level + by))
  if (next !== level) reparagraph(view, { level: next }, by > 0 ? 'Indent' : 'Less indent')
}
export function lineUp(view: DeckView, align: Align): void { const { addresses } = view; if (addresses.length > 0) view.edit([arrangeShapes(addresses, { align, to: addresses.length > 1 ? 'shapes' : 'slide' })], 'Line up') }
export function spread(view: DeckView, distribute: 'across' | 'down'): void { const { addresses } = view; if (addresses.length > 0) view.edit([arrangeShapes(addresses, { distribute, to: addresses.length > 2 ? 'shapes' : 'slide' })], 'Spread evenly') }
export function lines(view: DeckView, of: 'rows' | 'columns', what: 'before' | 'after' | 'delete'): void {
  const [id] = view.choice.shapes, box = cellBox(view)
  if (id === undefined) return
  const at = view.addressOf(id), size = tableSize(view.elementOf(id)), [from, to] = box === undefined ? [size[of] - 1, size[of] - 1] : of === 'rows' ? [box.fromRow, box.toRow] : [box.fromColumn, box.toColumn], count = to - from + 1
  if (what === 'delete') { const numbers = Array.from({ length: count }, (_, i) => from + i + 1); view.edit([of === 'rows' ? deleteTableRows(at, numbers) : deleteTableColumns(at, numbers)], of === 'rows' ? 'Delete rows' : 'Delete columns'); return }
  const before = what === 'before' ? from + 1 : to + 2
  view.edit([of === 'rows' ? insertTableRows(at, before, count) : insertTableColumns(at, before, count)], of === 'rows' ? 'Insert rows' : 'Insert columns')
}
