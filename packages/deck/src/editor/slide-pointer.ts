import type { MouseEvent, PointerEvent } from 'react'
import { placeholderType } from '../model/inherit.ts'
import { placeholderOf } from '../model/shapes.ts'
import { spotOfCell } from './chosen-cells.ts'
import type { DeckView } from './deck-view.ts'
import { placeNew } from './placing.ts'
import { chartTargetAt } from '@office/draw'
import { wordAround } from '@office/draw/editor'
import { cropHandles, cursorFor, handleAt, handlesOf, type Handle } from './handles.ts'
import { insideOf, boxAtPoint, cellAtPoint, choiceFor, shapeAtPoint, shapesWithin, spotOf } from './hit-shape.ts'
import type { ShapeSpot } from './page-drawings.ts'
import { dragOf, questionShown } from './states/deck-editor.ts'
import type { Held, Keys, Point } from './states/dragging.ts'

const keysOf = ({ shiftKey, altKey, ctrlKey, metaKey }: Pick<PointerEvent, 'shiftKey' | 'altKey' | 'ctrlKey' | 'metaKey'>): Keys => ({ keep: shiftKey, centred: altKey, free: ctrlKey || metaKey })
export class SlidePointer {
  readonly #view: DeckView
  #again: { readonly shape: string; readonly at: Point } | undefined
  #writes = false
  #by: number | undefined
  #cells: { readonly row: string; readonly column: string } | undefined
  constructor(view: DeckView) { this.#view = view }
  #slack(pixels: number): number { return pixels / (this.#view.stage?.scale ?? 1) }
  #handle(at: Point): Handle | undefined {
    const { state, canEdit, stage, chosen } = this.#view
    if (!canEdit || stage === undefined) return undefined
    const [only] = chosen
    return state.doing.kind === 'cropping' ? only === undefined ? undefined : handleAt(cropHandles(only.position), at, this.#slack(9)) : handleAt(handlesOf(chosen, stage.scale), at, this.#slack(8))
  }
  #line(at: Point): { readonly table: string; readonly of: 'rows' | 'columns'; readonly index: number } | undefined {
    const [spot] = this.#view.chosen, slack = this.#slack(4)
    if (!this.#view.canEdit || spot?.kind !== 'table' || this.#view.chosen.length !== 1) return undefined
    for (const { frame: f, row, rows, column, columns } of spot.drawn?.cells ?? []) {
      if (at.y >= f.y && at.y <= f.y + f.height && Math.abs(at.x - f.x - f.width) <= slack && f.x + f.width < spot.position.x + spot.position.width - slack) return { table: spot.id, of: 'columns', index: column + columns - 1 }
      if (at.x >= f.x && at.x <= f.x + f.width && Math.abs(at.y - f.y - f.height) <= slack && f.y + f.height < spot.position.y + spot.position.height - slack) return { table: spot.id, of: 'rows', index: row + rows - 1 }
    }
    return undefined
  }
  #start(event: PointerEvent, held: Held, from: Point): void { event.currentTarget.setPointerCapture(event.pointerId); this.#by = event.pointerId; this.#view.send({ kind: 'drag', held, from }) }
  #isOther(event: PointerEvent): boolean { return dragOf(this.#view.state) !== undefined && event.pointerId !== this.#by }
  readonly down = (event: PointerEvent): void => {
    if (this.#isOther(event)) return
    const view = this.#view, at = view.pointOf(event), { page, state, choice } = view
    this.#again = undefined
    this.#writes = false
    if (event.button !== 0 || at === undefined || page === undefined || questionShown(state) !== undefined) return
    if (state.doing.kind === 'placing') { event.preventDefault(); this.#start(event, { kind: 'draw', what: state.doing.what }, at); return }
    const handle = this.#handle(at), { writing } = view
    if (handle !== undefined && (writing === undefined || handle.held.kind !== 'turn')) { event.preventDefault(); this.#start(event, handle.held, at); return }
    const hit = shapeAtPoint(page, at, this.#slack(5)) ?? (view.canEdit ? boxAtPoint({ ...page, spots: page.spots.filter((s) => view.isPlaceholder(s.id)) }, at) : undefined), line = this.#line(at)
    if (line !== undefined) { event.preventDefault(); this.#start(event, { kind: 'line', ...line }, at); return }
    const cell = hit === undefined ? undefined : cellAtPoint(hit, at)
    if (writing !== undefined && hit !== undefined && writing.at === (cell === undefined ? view.addressOf(hit.id) : cell.place) && !event.shiftKey && this.#insideText(hit, at)) { this.#writes = true; return }
    if (writing !== undefined && hit !== undefined && event.shiftKey && writing.at.startsWith(view.addressOf(hit.id))) { this.#writes = true; return }
    event.preventDefault()
    view.takeKeys()
    if (hit === undefined) { if (!event.shiftKey) view.choose([]); this.#start(event, { kind: 'around' }, at); view.takeKeys(); return }
    const id = choiceFor(page, hit, choice.shapes, false), chosen = choice.shapes.includes(id)
    if (event.shiftKey) { if (hit.kind === 'table' && chosen && cell !== undefined && choice.cells !== undefined) view.send({ kind: 'choose', with: { kind: 'cells', table: hit.id, cells: { from: choice.cells.from, to: spotOfCell(cell) } } }); else view.send({ kind: 'choose', with: { kind: 'turn', shape: id } }); view.takeKeys(); return }
    if (chosen && choice.shapes.length === 1 && cell !== undefined && view.canEdit) { this.#cells = spotOfCell(cell); this.#again = { shape: id, at }; this.#start(event, { kind: 'cells', table: hit.id }, at); return }
    if (chosen && choice.shapes.length === 1) this.#again = { shape: id, at }
    if (!chosen) view.choose([id])
    view.takeKeys()
    if (view.canEdit && view.chosen.every((s) => !s.still)) this.#start(event, { kind: 'move' }, at)
  }
  #insideText(hit: ShapeSpot, at: Point): boolean {
    if (hit.kind === 'table') return true
    const slack = this.#slack(4), { x, y, width, height, rotation } = hit.position
    return rotation !== 0 || at.x > x + slack && at.y > y + slack && at.x < x + width - slack && at.y < y + height - slack
  }
  readonly mouseDown = (event: MouseEvent): void => { if (this.#writes) this.#view.writing?.pointer.down(event); else if (event.button === 0) event.preventDefault() }
  readonly move = (event: PointerEvent): void => {
    const view = this.#view, at = view.pointOf(event), drag = dragOf(view.state)
    if (at === undefined || view.page === undefined || this.#isOther(event)) return
    if (drag === undefined) { if (event.buttons === 0) this.#look(event, at); return }
    view.send({ kind: 'dragOn', with: { to: at, slack: this.#slack(3), ...keysOf(event) } })
    if (drag.held.kind === 'cells' && this.#cells !== undefined) { const spot = spotOf(view.page, drag.held.table), cell = spot === undefined ? undefined : cellAtPoint(spot, at); this.#over = cell === undefined ? this.#over : spotOfCell(cell) }
  }
  #over: { readonly row: string; readonly column: string } | undefined
  #look(event: PointerEvent, at: Point): void {
    const view = this.#view, { page, state } = view, target = event.currentTarget
    if (page === undefined || !(target instanceof HTMLElement)) return
    const handle = this.#handle(at), line = handle === undefined ? this.#line(at) : undefined, hit = shapeAtPoint(page, at, this.#slack(5)), id = hit === undefined ? undefined : choiceFor(page, hit, view.choice.shapes, false), writes = view.writing !== undefined && hit !== undefined && view.writing.at.startsWith(view.addressOf(hit.id)) && this.#insideText(hit, at)
    view.hoverOn(view.canSay ? id : undefined)
    target.style.cursor = state.doing.kind === 'placing' ? 'crosshair' : handle !== undefined ? cursorFor(handle) : line !== undefined ? (line.of === 'columns' ? 'col-resize' : 'row-resize') : writes ? 'text' : hit === undefined ? 'default' : id !== undefined && view.choice.shapes.includes(id) && (hit.drawn?.text !== undefined || hit.kind === 'table') && this.#insideText(hit, at) && view.canEdit ? 'text' : view.canEdit && !hit.still ? 'move' : 'default'
  }
  readonly up = (event: PointerEvent): void => {
    const view = this.#view, drag = dragOf(view.state), at = view.pointOf(event), again = this.#again
    if (drag === undefined || at === undefined || this.#isOther(event)) return
    view.send({ kind: 'dragOn', with: { to: at, slack: this.#slack(3), ...keysOf(event) } })
    const now = dragOf(view.state) ?? drag, { page, choice } = view
    this.#again = undefined
    if (now.held.kind === 'draw') { const made = view.drawing(); view.send({ kind: 'drop' }); if (made !== undefined) placeNew(view, now.held.what, made.position); return }
    if (now.held.kind === 'around') { const inside = now.began && page !== undefined ? shapesWithin(page, now.from, now.to, []) : []; view.send({ kind: 'drop' }); if (now.began) view.choose(event.shiftKey ? [...choice.shapes, ...inside] : inside); return }
    if (now.held.kind === 'cells') {
      const { table } = now.held, from = this.#cells, to = this.#over ?? from
      this.#over = undefined
      view.send({ kind: 'drop' })
      if (from === undefined || to === undefined) return
      if (now.began && (from.row !== to.row || from.column !== to.column)) view.send({ kind: 'choose', with: { kind: 'cells', table, cells: { from, to } } }); else this.#writeAt(table, now.from, from)
      return
    }
    if (!now.began) {
      view.send({ kind: 'drop' })
      if (again === undefined || page === undefined) return
      const hit = shapeAtPoint(page, again.at, this.#slack(5)) ?? spotOf(page, again.shape)
      if (hit?.id === again.shape) this.#writeAt(hit.id, again.at); else if (hit !== undefined) view.choose([choiceFor(page, hit, choice.shapes, true)])
      return
    }
    view.drop()
  }
  #writeAt(shape: string, at: Point, cell?: { readonly row: string; readonly column: string }): void {
    const view = this.#view, spot = view.spot(shape)
    if (!view.canEdit || spot === undefined || cell === undefined && !spot.writes) return
    const writing = view.write(shape, cell), on = writing?.pointAt(at)
    if (writing === undefined) return
    const found = on === undefined ? undefined : writing.writer.text.spotAt({ page: 0, ...on })
    if (found !== undefined) writing.writer.choose(found)
  }
  readonly lost = (event: PointerEvent): void => { if (this.#isOther(event)) return; this.#again = undefined; this.#view.send({ kind: 'drop' }) }
  readonly left = (): void => { this.#view.hoverOn(undefined) }
  readonly twice = (event: MouseEvent): void => {
    const view = this.#view, at = view.pointOf(event), { page, choice, writing } = view
    if (at === undefined || page === undefined || !view.canEdit) return
    if (writing !== undefined) { if (!this.#writes) { const spot = writing.writer.state.head, text = writing.writer.text.textOf(spot.block) ?? '', { from, to } = wordAround(text, spot.at); writing.writer.choose({ block: spot.block, at: from }, { block: spot.block, at: to }) } return }
    const hit = shapeAtPoint(page, at, this.#slack(5)) ?? boxAtPoint(page, at)
    if (hit === undefined) return
    if (hit.kind === 'picture') { view.choose([hit.id]); return }
    if (hit.kind === 'chart') {
      const { position } = hit, { x, y } = insideOf(position, at)
      const mark = chartTargetAt(hit.drawn?.targets ?? [], { x: position.flipH ? position.width - x : x, y: position.flipV ? position.height - y : y })
      view.send({ kind: 'choose', with: { kind: 'shapes', shapes: [hit.id], mark } })
      if (view.panel !== 'chart') view.openPanel('chart')
      return
    }
    const holder = placeholderOf(view.elementOf(hit.id)), type = holder === undefined ? undefined : placeholderType(holder)
    if (type === 'pic' && hit.drawn?.text !== undefined) { view.choose([hit.id]); view.openDialog('picture'); return }
    const cell = cellAtPoint(hit, at)
    if (choice.shapes[0] === hit.id || hit.groups.length === 0) this.#writeAt(hit.id, at, cell === undefined ? undefined : spotOfCell(cell)); else view.choose([choiceFor(page, hit, choice.shapes, true)])
  }
  readonly menu = (event: MouseEvent): void => {
    const view = this.#view, at = view.pointOf(event), { page, choice } = view
    event.preventDefault()
    if (at === undefined || page === undefined) return
    const place = { x: event.clientX, y: event.clientY }, hit = shapeAtPoint(page, at, this.#slack(5))
    if (view.writing !== undefined && hit !== undefined && view.writing.at.startsWith(view.addressOf(hit.id))) { view.openMenu({ of: 'text', ...place }); return }
    if (hit === undefined) { view.choose([]); view.openMenu({ of: 'desk', ...place }); return }
    const id = choiceFor(page, hit, choice.shapes, false), cell = cellAtPoint(hit, at)
    if (cell !== undefined && choice.cells === undefined) { const one = spotOfCell(cell); view.send({ kind: 'choose', with: { kind: 'cells', table: hit.id, cells: { from: one, to: one } } }) } else if (!choice.shapes.includes(id)) view.choose([id])
    view.openMenu({ of: cell === undefined ? 'shape' : 'cells', ...place })
  }
  readonly dropped = (files: readonly File[], event: { readonly clientX: number; readonly clientY: number }): void => { this.#view.putFiles(files, this.#view.pointOf(event)) }
}
