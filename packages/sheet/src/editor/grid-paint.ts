import { PagePainter, type Frame, type ShownPicture } from '@office/draw'
import { spotOfLink } from '../changing/linked-cells.ts'
import { surfaceOf, type Surface } from '@office/draw/editor'
import { boxIn } from '../model/boxes.ts'
import type { Box } from '../model/address.ts'
import { readAreaName } from '../model/place.ts'
import { gridColour, paneInstructions } from '../layout/view.ts'
import { wholeMerges, overlapping } from './ground.ts'
import { referencesInText, wordsIn } from './formula-words.ts'
import { gridColours as colours, referenceColours } from './grid-colours.data.ts'
import { paintHeads } from './head-paint.ts'
import { choiceOfKeys } from './choice-keys.ts'
import { frameInPane, type Pane, type Panes } from './panes.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, currentPick } from './states/choosing.ts'
import { cellsUnder } from './drawings-here.ts'
import { fillBox, movedBox } from './states/dragging.ts'
import { gripsOf, reshaped } from './reshaping.ts'
import { fieldOf } from './states/sheet-editor.ts'

type Context = CanvasRenderingContext2D
export interface PictureBook { readonly picture: (media: string) => ShownPicture<CanvasImageSource> | undefined }
export interface Outline { readonly box: Box; readonly colour: string; readonly width: number; readonly dash?: readonly number[]; readonly fill?: string; readonly name?: string | undefined; readonly frame?: Frame }

export function outlinesOf(view: SheetView): readonly Outline[] {
  const { state, sheet, book } = view, field = fieldOf(state), outlines: Outline[] = [], held = view.host.view()
  for (const person of held.people) {
    const name = view.tags.has(person) ? (held.held.get(person.place ?? '')?.connection === person.connection ? `${person.name} is typing` : person.name) : undefined
    const drawn = person.connection === held.me?.connection ? undefined : view.measured().marks.drawings.find((d) => d.drawing.id === person.place)
    if (drawn !== undefined) { outlines.push({ box: cellsUnder(view.measured().metrics, drawn.frame), frame: drawn.frame, colour: person.colour, width: 2, name }); continue }
    const named = person.connection === held.me?.connection || person.place === undefined ? undefined : readAreaName(person.place.split('/').slice(0, 3).join('/'))
    if (named?.sheet !== sheet.id || named.rows === undefined || named.columns === undefined) continue
    const box = boxIn(sheet, { fromRow: named.rows.from, toRow: named.rows.to, fromColumn: named.columns.from, toColumn: named.columns.to })
    if (box !== undefined) outlines.push({ box, colour: person.colour, width: 2, name })
  }
  const { copied } = view
  if (copied?.sheet === sheet.id) for (const pick of choiceOfKeys(sheet, copied.keys).picks) outlines.push({ box: wholeMerges(view.ground, boxOfPick(pick)), colour: colours.copied, width: 1.5, dash: [5, 3] })
  if (field !== undefined) for (const { address, colour } of referencesInText(wordsIn(field.text))) {
    const on = address.sheet === undefined ? view.sheetOf(field.sheet) : book.sheetNamed(address.sheet), ink = referenceColours[colour % referenceColours.length] ?? referenceColours[0]
    if (on?.id === sheet.id && address.box !== undefined) outlines.push({ box: wholeMerges(view.ground, address.box), colour: ink, width: 1.5, fill: `${ink}12` })
  }
  if (state.doing.kind === 'dragging') {
    const { drag } = state.doing, box = drag.kind === 'fill' ? fillBox(drag)?.box : drag.kind === 'move' ? movedBox(drag) : undefined
    if (box !== undefined) outlines.push({ box, colour: colours.accent, width: 2, dash: [3, 2] })
  }
  return outlines
}
export class GridPaint {
  #painter: PagePainter<Path2D, CanvasImageSource> | undefined
  readonly #pictures: PictureBook
  constructor(pictures: PictureBook) { this.#pictures = pictures }
  readonly draw = (view: SheetView, canvas: HTMLCanvasElement, panes: Panes): void => {
    const surface = surfaceOf(canvas)
    if (surface === undefined) return
    const { context } = surface, painter = this.#painter ??= new PagePainter({ path: (path) => new Path2D(path), picture: this.#pictures.picture }, view.fonts), { sheet } = view, { metrics } = panes
    context.globalAlpha = 1
    context.fillStyle = colours.paper
    context.fillRect(0, 0, surface.width, surface.height)
    const outlines = outlinesOf(view)
    for (const pane of panes.list) within(context, pane.frame, () => {
      context.save()
      context.translate(pane.x, pane.y)
      context.scale(panes.scale, panes.scale)
      painter.draw(context, paneInstructions(metrics, linesOf(panes, pane), { gridLines: sheet.parts.view.gridLines ? gridColour : undefined }))
      context.restore()
      context.globalAlpha = 1
      paintMarks(context, view, panes, pane)
      paintChoice(context, view, panes, pane)
      for (const outline of outlines) paintOutline(context, panes, pane, outline)
      paintDrawingFrame(context, view, panes, pane)
    })
    paintStill(surface, panes)
    paintHeads(context, view, panes)
  }
}
const linesOf = ({ metrics, scale }: Panes, { x, y, frame }: Pane): { readonly rows: readonly number[]; readonly columns: readonly number[] } => ({ rows: metrics.rows.between((frame.y - y) / scale, (frame.y - y + frame.height) / scale), columns: metrics.columns.between((frame.x - x) / scale, (frame.x - x + frame.width) / scale) })
export function within(context: Context, { x, y, width, height }: Frame, paint: () => void): void {
  context.save()
  context.beginPath()
  context.rect(x, y, width, height)
  context.clip()
  paint()
  context.restore()
}
const sharpen = (n: number, sharpness: number): number => Math.round(n * sharpness) / sharpness
export function ring(context: Context, { x, y, width, height }: Frame, colour: string, thick: number, sharpness: number): void {
  const left = sharpen(x, sharpness), top = sharpen(y, sharpness), right = sharpen(x + width, sharpness), bottom = sharpen(y + height, sharpness)
  context.fillStyle = colour
  context.fillRect(left, top, right - left, thick)
  context.fillRect(left, bottom - thick, right - left, thick)
  context.fillRect(left, top, thick, bottom - top)
  context.fillRect(right - thick, top, thick, bottom - top)
}
const onPane = ({ scale }: Panes, pane: Pane, { x, y, width, height }: Frame): Frame => ({ x: pane.x + x * scale, y: pane.y + y * scale, width: width * scale, height: height * scale })
function paintOutline(context: Context, panes: Panes, pane: Pane, { box, colour, width, dash, fill, name, frame: placed }: Outline): void {
  if (!overlapping(box, pane.seen)) return
  const at = placed === undefined ? frameInPane(panes, pane, box) : onPane(panes, pane, placed), frame = { x: at.x - 1, y: at.y - 1, width: at.width + 1, height: at.height + 1 }
  if (fill !== undefined) { context.fillStyle = fill; context.fillRect(frame.x, frame.y, frame.width, frame.height) }
  if (dash === undefined) ring(context, frame, colour, width, panes.sharpness)
  else {
    context.strokeStyle = colour
    context.lineWidth = width
    context.setLineDash([...dash])
    context.strokeRect(frame.x + width / 2, frame.y + width / 2, frame.width - width, frame.height - width)
    context.setLineDash([])
  }
  if (name === undefined || box.fromRow <= panes.still.rows && pane.seen.fromRow > panes.still.rows) return
  context.font = '500 11px ui-sans-serif, -apple-system, "Segoe UI", system-ui, sans-serif'
  const wide = context.measureText(name).width + 10, above = frame.y - 16 >= pane.frame.y
  context.fillStyle = colour
  context.fillRect(frame.x, above ? frame.y - 16 : frame.y + frame.height, wide, 16)
  context.fillStyle = '#ffffff'
  context.textAlign = 'left'
  context.textBaseline = 'middle'
  context.fillText(name, frame.x + 5, (above ? frame.y - 16 : frame.y + frame.height) + 8.5)
}
function paintChoice(context: Context, view: SheetView, panes: Panes, pane: Pane): void {
  const { state, ground, sheet } = view, field = fieldOf(state)
  if (field !== undefined && view.sheetOf(field.sheet).id !== sheet.id) return
  const { choice } = state, active = wholeMerges(ground, { fromRow: choice.active.row, toRow: choice.active.row, fromColumn: choice.active.column, toColumn: choice.active.column }), single = choice.picks.length === 1, dragged = state.doing.kind === 'dragging' && state.doing.drag.kind === 'select' ? state.doing.drag : undefined
  const boxes = choice.picks.map((pick, i) => { const box = wholeMerges(ground, boxOfPick(dragged !== undefined && i === choice.current ? { ...pick, to: dragged.to } : pick)); return pick.whole === 'cells' ? box : boxOfPick(pick) })
  context.save()
  context.beginPath()
  for (const box of boxes) { const f = frameInPane(panes, pane, box); context.rect(f.x, f.y, f.width, f.height) }
  context.clip()
  const hole = frameInPane(panes, pane, active), { frame } = pane
  context.beginPath()
  context.rect(frame.x, frame.y, frame.width, frame.height)
  context.rect(hole.x, hole.y, hole.width, hole.height)
  context.fillStyle = colours.accentSoft
  if (!single || boxes[0] !== undefined && !sameBox(boxes[0], active)) context.fill('evenodd')
  context.restore()
  for (const box of single ? boxes : [...boxes, active]) {
    const f = frameInPane(panes, pane, box)
    ring(context, { x: f.x - 1.5, y: f.y - 1.5, width: f.width + 2, height: f.height + 2 }, colours.accent, single ? 2 : 1, panes.sharpness)
  }
  const [box] = boxes
  if (!single || box === undefined || !view.canEdit || field !== undefined || choice.picks[0].whole === 'sheet') return
  const f = frameInPane(panes, pane, box), { whole } = currentPick(choice), x = whole === 'rows' ? Math.max(f.x, pane.frame.x) + 4 : f.x + f.width, y = whole === 'columns' ? Math.max(f.y, pane.frame.y) + 4 : f.y + f.height
  context.fillStyle = colours.paper
  context.fillRect(sharpen(x - 4.5, panes.sharpness), sharpen(y - 4.5, panes.sharpness), 8, 8)
  context.fillStyle = colours.accent
  context.fillRect(sharpen(x - 3.5, panes.sharpness), sharpen(y - 3.5, panes.sharpness), 6, 6)
}
const sameBox = (a: Box, b: Box): boolean => a.fromRow === b.fromRow && a.toRow === b.toRow && a.fromColumn === b.fromColumn && a.toColumn === b.toColumn
export const buttonSize = 16
export const buttonFrame = (cell: Frame): Frame => ({ x: cell.x + cell.width - buttonSize - 2, y: cell.y + Math.max(1, cell.height - buttonSize - 2), width: buttonSize, height: Math.min(buttonSize, cell.height - 2) })
function corner(context: Context, colour: string, points: readonly (readonly [number, number])[]): void {
  context.fillStyle = colour
  context.beginPath()
  for (const [x, y] of points) context.lineTo(x, y)
  context.fill()
}
function paintMarks(context: Context, view: SheetView, panes: Panes, pane: Pane): void {
  const { seen } = pane, { marks, ground } = view.measured(), { sheet, waiting, state } = view, many = waiting.count > 0, { rows } = panes.metrics
  for (let row = seen.fromRow; row <= seen.toRow; row++) {
    if (rows.hidden(row)) continue
    for (let column = seen.fromColumn; column <= seen.toColumn; column++) {
      const key = `${row}:${column}`, note = marks.notes.has(key), comment = marks.comments.has(key), button = marks.filters.get(key)
      const r = many ? sheet.rows.keyAt(row) : undefined, c = many ? sheet.columns.keyAt(column) : undefined, waits = r !== undefined && c !== undefined && waiting.isWaiting(sheet.id, r, c)
      if (!note && !comment && button === undefined && !waits) continue
      const f = frameInPane(panes, pane, ground.mergeAt({ row, column }) ?? { fromRow: row, toRow: row, fromColumn: column, toColumn: column }), right = f.x + f.width - 1, bottom = f.y + f.height - 1, size = Math.min(6, f.width / 2, f.height / 2)
      if (note) corner(context, colours.note, [[right - size, f.y], [right, f.y], [right, f.y + size]])
      if (comment) corner(context, colours.comment, [[right - size - 1, f.y], [right, f.y], [right, f.y + size + 1], [right - size - 1, f.y + size + 1], [right - size - 1, f.y]])
      if (waits) { corner(context, colours.paper, [[f.x, bottom - 8], [f.x + 8, bottom], [f.x, bottom]]); corner(context, colours.waiting, [[f.x + 1, bottom - 1.5 - size], [f.x + 1 + size, bottom - 1.5], [f.x + 1, bottom - 1.5]]) }
      if (button !== undefined) paintButton(context, buttonFrame(f), button.active ? 'filtered' : 'open', panes.sharpness)
    }
  }
  paintLost(context, view, panes, pane)
  paintBreaks(context, view, panes, pane)
  const { active } = state.choice, list = view.canEdit && fieldOf(state) === undefined && view.listAt(active) !== undefined ? frameInPane(panes, pane, ground.mergeAt(active) ?? { fromRow: active.row, toRow: active.row, fromColumn: active.column, toColumn: active.column }) : undefined
  if (list !== undefined) paintButton(context, listFrame(list), 'open', panes.sharpness)
}
function paintLost(context: Context, { links, sheet }: SheetView, panes: Panes, pane: Pane): void {
  for (const link of links.all) {
    const at = link.state === 'gone' ? spotOfLink(link.at) : undefined, row = at?.sheet === sheet.id ? sheet.rows.positionOf(at.row) : undefined, column = at === undefined ? undefined : sheet.columns.positionOf(at.column)
    if (row === undefined || column === undefined || row < pane.seen.fromRow || row > pane.seen.toRow || column < pane.seen.fromColumn || column > pane.seen.toColumn) continue
    const f = frameInPane(panes, pane, { fromRow: row, toRow: row, fromColumn: column, toColumn: column })
    context.fillStyle = colours.paper
    context.fillRect(f.x, f.y, f.width - 1, f.height - 1)
    context.fillStyle = colours.note
    context.font = `${Math.min(12, f.height * 0.7)}px ui-sans-serif, -apple-system, "Segoe UI", system-ui, sans-serif`
    context.textBaseline = 'middle'
    context.textAlign = 'right'
    context.fillText('#REF!', f.x + f.width - 4, f.y + f.height / 2, Math.max(1, f.width - 6))
    context.textAlign = 'left'
  }
}
export const listFrame = (cell: Frame): Frame => ({ x: cell.x + cell.width + 2, y: cell.y + Math.max(0, cell.height - 18), width: 18, height: Math.min(18, cell.height) })
function paintButton(context: Context, f: Frame, look: 'open' | 'filtered', sharpness: number): void {
  const x = sharpen(f.x, sharpness), y = sharpen(f.y, sharpness), middle = x + f.width / 2, centre = y + f.height / 2
  context.fillStyle = look === 'filtered' ? colours.headOn : colours.button
  context.fillRect(x, y, f.width, f.height)
  ring(context, { x, y, width: f.width, height: f.height }, look === 'filtered' ? colours.accent : colours.buttonLine, 1, sharpness)
  context.strokeStyle = look === 'filtered' ? colours.accent : colours.buttonInk
  context.lineWidth = 1.5
  context.lineCap = 'round'
  context.lineJoin = 'round'
  context.beginPath()
  if (look === 'open') { context.moveTo(middle - 3, centre - 1.5); context.lineTo(middle, centre + 1.5); context.lineTo(middle + 3, centre - 1.5) }
  else { context.moveTo(middle - 4, centre - 3); context.lineTo(middle + 4, centre - 3); context.lineTo(middle + 1, centre + 0.5); context.lineTo(middle + 1, centre + 3.5); context.lineTo(middle - 1, centre + 2.5); context.lineTo(middle - 1, centre + 0.5); context.closePath() }
  context.stroke()
}
function paintBreaks(context: Context, view: SheetView, panes: Panes, pane: Pane): void {
  const { marks } = view.measured(), { seen, frame } = pane
  if (!view.breaksShown) return
  context.strokeStyle = colours.breaks
  context.lineWidth = 1.5
  context.setLineDash([6, 4])
  context.beginPath()
  for (const row of marks.rowBreaks) if (row >= seen.fromRow && row <= seen.toRow + 1) { const y = sharpen(pane.y + panes.metrics.rows.start(row) * panes.scale, panes.sharpness) - 0.75; context.moveTo(frame.x, y); context.lineTo(frame.x + frame.width, y) }
  for (const column of marks.columnBreaks) if (column >= seen.fromColumn && column <= seen.toColumn + 1) { const x = sharpen(pane.x + panes.metrics.columns.start(column) * panes.scale, panes.sharpness) - 0.75; context.moveTo(x, frame.y); context.lineTo(x, frame.y + frame.height) }
  context.stroke()
  context.setLineDash([])
  for (const area of marks.printAreas) if (overlapping(area, seen)) ring(context, frameInPane(panes, pane, area), colours.breaks, 2, panes.sharpness)
}
function paintDrawingFrame(context: Context, view: SheetView, panes: Panes, pane: Pane): void {
  const placed = view.measured().marks.drawings.find((d) => d.drawing.id === view.drawing)
  if (placed === undefined) return
  const { doing } = view.state, drag = doing.kind === 'dragging' && doing.drag.kind === 'object' ? doing.drag : undefined
  const f = drag === undefined ? placed.frame : reshaped(placed.frame, { edge: drag.edge, keep: drag.keep, x: (drag.now.column - drag.began.column) / panes.scale, y: (drag.now.row - drag.began.row) / panes.scale }), frame = { x: pane.x + f.x * panes.scale, y: pane.y + f.y * panes.scale, width: f.width * panes.scale, height: f.height * panes.scale }
  ring(context, { x: frame.x - 1, y: frame.y - 1, width: frame.width + 2, height: frame.height + 2 }, colours.accent, 1.5, panes.sharpness)
  if (!view.canEdit) return
  context.fillStyle = colours.paper
  for (const { x, y } of gripsOf(frame)) {
    context.fillRect(x - 4, y - 4, 8, 8)
    ring(context, { x: x - 4, y: y - 4, width: 8, height: 8 }, colours.accent, 1.5, panes.sharpness)
  }
}
function paintStill({ context, width, height, sharpness }: Surface, { heads, still }: Panes): void {
  context.fillStyle = colours.still
  if (still.columns > 0) context.fillRect(sharpen(heads.x + still.x, sharpness) - 1, heads.y, 1, height - heads.y)
  if (still.rows > 0) context.fillRect(heads.x, sharpen(heads.y + still.y, sharpness) - 1, width - heads.x, 1)
}
