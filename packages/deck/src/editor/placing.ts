import type { ShapePosition } from '../model/position.ts'
import type { DeckView } from './deck-view.ts'
import { addShape, addTable } from './raw-edits.ts'

const least = 4
const usual = (what: string): { readonly width: number; readonly height: number } => (what === 'text' ? { width: 240, height: 36 } : what === 'line' || what.includes('Connector') ? { width: 144, height: 0 } : what === 'table' ? { width: 480, height: 120 } : { width: 144, height: 108 })
export function placeNew(view: DeckView, what: string, drawn: ShapePosition, rows = 3, columns = 4): void {
  const { slide } = view.choice, small = drawn.width < least && drawn.height < least, { width, height } = small ? usual(what) : what === 'text' ? { width: Math.max(drawn.width, 24), height: Math.max(drawn.height, 24) } : drawn
  const { x, y, flipH, flipV } = drawn, position = { x, y, width, height, ...(flipH ? { flipH } : {}), ...(flipV ? { flipV } : {}) }
  if (what === 'table') { view.editNew([addTable(slide, position, rows, columns)], 'Add a table'); return }
  if (view.editNew([addShape(slide, what, position)], what === 'text' ? 'Add a text box' : 'Add a shape') && what === 'text') { const [id] = view.choice.shapes; if (id !== undefined) view.write(id) }
}
export function placeInMiddle(view: DeckView, what: string, rows?: number, columns?: number): void {
  const { width, height } = usual(what), { size } = view.deck
  placeNew(view, what, { x: (size.width - width) / 2, y: (size.height - height) / 2, width, height, rotation: 0, flipH: false, flipV: false }, rows, columns)
}
