import type { MouseEvent, PointerEvent } from 'react'
import { pointIn, type Stop } from '@office/draw/editor'
import { chartTargetAt, type Frame } from '@office/draw'
import { explain } from './explaining.ts'
import { wholeMerges } from './ground.ts'
import { buttonFrame, listFrame } from './grid-paint.ts'
import { groupsIn, type Group } from './head-paint.ts'
import { openList, pointAt } from './grid-keys.ts'
import type { Box } from '../model/address.ts'
import { addressOfBox } from './command-edits.ts'
import { selectAll } from './commands.ts'
import { hitAt, spotNear, type Hit, type Panes } from './panes.ts'
import { copyCells, fillCells, moveCells, setGroup, setSize } from './raw-edits.ts'
import { edgeAt, edgeCursor, inside, isInsideEdge, reshaped } from './reshaping.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, currentPick, isInside, sameSpot, type Choice, type Spot } from './states/choosing.ts'
import { fillBox, movedBox, sizedTo, type Dragging, type Edge } from './states/dragging.ts'
import { fieldOf, questionShown } from './states/sheet-editor.ts'
import { mayPoint } from './states/typing.ts'

type Press = PointerEvent<HTMLElement>
interface Point { readonly x: number; readonly y: number }
type Grip = { readonly kind: 'fill' } | { readonly kind: 'move' } | { readonly kind: 'button' } | { readonly kind: 'list' } | { readonly kind: 'object'; readonly id: string; readonly edge: Edge } | { readonly kind: 'group'; readonly group: Group; readonly of: 'rows' | 'columns' } | { readonly kind: 'plain' }
type Going = { readonly kind: 'drag'; readonly since: number } | { readonly kind: 'point'; readonly from: Spot; readonly whole: 'cells' | 'rows' | 'columns' } | undefined
const inFrame = ({ x, y }: Point, f: Frame, more = 0): boolean => x >= f.x - more && x <= f.x + f.width + more && y >= f.y - more && y <= f.y + f.height + more
const oneBox = ({ row, column }: Spot): { readonly fromRow: number; readonly toRow: number; readonly fromColumn: number; readonly toColumn: number } => ({ fromRow: row, toRow: row, fromColumn: column, toColumn: column })

export class GridPointer {
  readonly #view: SheetView
  #going: Going
  #finger: number | undefined
  #last: Point | undefined
  #pulling: Stop | undefined
  constructor(view: SheetView) { this.#view = view }

  #grip(at: Point, hit: Hit): Grip {
    const view = this.#view, { panes, state, ground } = view
    if (panes === undefined) return { kind: 'plain' }
    if (hit.kind === 'groups') {
      const group = groupsIn(view, hit.of, Math.max(1, hit.line - 1), hit.line).find((g) => g.level === hit.level && (g.to + 1 === hit.line || hit.line >= g.from && hit.line <= g.to))
      return group === undefined ? { kind: 'plain' } : { kind: 'group', group, of: hit.of }
    }
    if (hit.kind !== 'cell') return { kind: 'plain' }
    const placed = [...view.measured().marks.drawings].reverse().find((d) => { const f = this.#onScreen(panes, d.frame, hit.spot); return inFrame(at, f, view.drawing === d.drawing.id ? 5 : 0) })
    if (placed !== undefined) { const f = this.#onScreen(panes, placed.frame, hit.spot); return { kind: 'object', id: placed.drawing.id, edge: view.canEdit && view.drawing === placed.drawing.id ? edgeAt(f, at.x, at.y, 7) ?? inside : inside } }
    const button = view.measured().marks.filters.get(`${hit.spot.row}:${hit.spot.column}`), cell = view.frameOf(wholeMerges(ground, oneBox(hit.spot)))
    if (button !== undefined && cell !== undefined && inFrame(at, buttonFrame(cell))) return { kind: 'button' }
    if (!view.canEdit || fieldOf(state) !== undefined) return { kind: 'plain' }
    const active = view.frameOf(wholeMerges(ground, oneBox(state.choice.active)))
    if (active !== undefined && view.listAt(state.choice.active) !== undefined && inFrame(at, listFrame(active))) return { kind: 'list' }
    const pick = currentPick(state.choice), f = state.choice.picks.length === 1 && pick.whole !== 'sheet' ? view.frameOf(wholeMerges(ground, boxOfPick(pick))) : undefined
    if (f === undefined) return { kind: 'plain' }
    const corner = { x: pick.whole === 'rows' ? Math.max(f.x, panes.heads.x) + 4 : f.x + f.width, y: pick.whole === 'columns' ? Math.max(f.y, panes.heads.y) + 4 : f.y + f.height }
    if (Math.abs(at.x - corner.x) <= 5 && Math.abs(at.y - corner.y) <= 5) return { kind: 'fill' }
    return inFrame(at, f, 2.5) && !inFrame(at, f, -2.5) ? { kind: 'move' } : { kind: 'plain' }
  }
  #onScreen(panes: Panes, frame: Frame, near: Spot): Frame {
    const pane = panes.list.find((p) => p.stillRows === (near.row <= panes.still.rows) && p.stillColumns === (near.column <= panes.still.columns)) ?? panes.list[0]
    return { x: (pane?.x ?? 0) + frame.x * panes.scale, y: (pane?.y ?? 0) + frame.y * panes.scale, width: frame.width * panes.scale, height: frame.height * panes.scale }
  }
  readonly down = (event: Press): void => {
    const view = this.#view, { panes, state } = view, at = pointIn(event.currentTarget, event)
    if (panes === undefined || event.button > 0 || at.x > panes.width || at.y > panes.height || questionShown(state) !== undefined) return
    event.preventDefault()
    if (this.#isOther(event)) return
    view.takeKeys()
    view.forgetTab()
    const hit = hitAt(panes, at.x, at.y), field = fieldOf(state), add = event.ctrlKey || event.metaKey
    this.#last = at
    if (field !== undefined) {
      if (mayPoint(field) && hit.kind !== 'corner' && hit.kind !== 'groups') { this.#hold(event); this.#point(hit, add); return }
      view.typing.finish()
      if (fieldOf(view.state) !== undefined || questionShown(view.state) !== undefined) return
    }
    const grip = this.#grip(at, hit)
    if (grip.kind !== 'object') view.chooseDrawing(undefined)
    if (grip.kind === 'button' || grip.kind === 'list') { if (hit.kind === 'cell' && grip.kind === 'button') view.choose({ from: hit.spot, to: hit.spot, whole: 'cells' }); openList(view); return }
    if (grip.kind === 'group') { this.#fold(grip.of, grip.group); return }
    if (hit.kind === 'corner') { selectAll(view); return }
    if (hit.kind === 'groups') return
    this.#hold(event)
    const drag = this.#begin(at, hit, grip, event.shiftKey, add)
    if (drag === undefined) return
    this.#going = { kind: 'drag', since: view.begun.since }
    view.send({ kind: 'drag', drag })
  }
  #hold(event: Press): void { this.#finger = event.pointerId; event.currentTarget.setPointerCapture(event.pointerId) }
  #isOther({ pointerId }: Press): boolean { return this.#finger !== undefined && this.#finger !== pointerId }
  #begin(at: Point, hit: Extract<Hit, { readonly kind: 'cell' | 'row' | 'column' }>, grip: Grip, extend: boolean, add: boolean): Dragging | undefined {
    const view = this.#view, { choice } = view.state, pick = currentPick(choice), { rows, columns } = view.ground
    if (grip.kind === 'object') { view.chooseDrawing(grip.id); return view.canEdit ? { kind: 'object', id: grip.id, began: { row: at.y, column: at.x }, now: { row: at.y, column: at.x }, edge: grip.edge, keep: false } : undefined }
    if (hit.kind === 'cell') {
      if (grip.kind === 'fill') return { kind: 'fill', of: wholeMerges(view.ground, boxOfPick(pick)), to: { row: boxOfPick(pick).toRow, column: boxOfPick(pick).toColumn } }
      if (grip.kind === 'move' && !extend && !add) return { kind: 'move', of: wholeMerges(view.ground, boxOfPick(pick)), from: hit.spot, to: hit.spot, copy: false }
      if (extend) view.send({ kind: 'choose', with: { kind: 'reach', to: hit.spot, whole: 'cells' } })
      else { const merge = view.ground.mergeAt(hit.spot), first = merge === undefined ? hit.spot : { row: merge.fromRow, column: merge.fromColumn }; view.send({ kind: 'choose', with: { kind: add ? 'add' : 'pick', at: first } }) }
      return { kind: 'select', from: hit.spot, to: currentPick(view.state.choice).to }
    }
    const isRow = hit.kind === 'row', of = isRow ? 'rows' : 'columns', { panes } = view
    if (hit.edge !== undefined && view.canEdit && panes !== undefined) { const lines = isRow ? panes.metrics.rows : panes.metrics.columns; return { kind: 'size', of, line: hit.edge, began: isRow ? at.y : at.x, now: isRow ? at.y : at.x, size: lines.size(hit.edge) * panes.scale } }
    const from = isRow ? { row: hit.line, column: 1 } : { row: 1, column: hit.line }, to = isRow ? { row: hit.line, column: columns } : { row: rows, column: hit.line }
    if (extend) { const { active } = choice; view.send({ kind: 'choose', with: { kind: 'replace', choice: { active, picks: [{ from: isRow ? { row: active.row, column: 1 } : { row: 1, column: active.column }, to, whole: of }], current: 0 } } }) }
    else if (add) { view.send({ kind: 'choose', with: { kind: 'add', at: from, whole: of } }); view.send({ kind: 'choose', with: { kind: 'reach', to } }) }
    else view.send({ kind: 'choose', with: { kind: 'pick', at: from, to, whole: of } })
    return { kind: 'select', from, to }
  }
  #point(hit: Exclude<Hit, { readonly kind: 'corner' | 'groups' }>, add: boolean): void {
    const { rows, columns } = this.#view.ground, whole = hit.kind === 'cell' ? 'cells' : hit.kind === 'row' ? 'rows' : 'columns', from = hit.kind === 'cell' ? hit.spot : hit.kind === 'row' ? { row: hit.line, column: 1 } : { row: 1, column: hit.line }
    this.#going = { kind: 'point', from, whole }
    pointAt(this.#view, from, hit.kind === 'cell' ? from : hit.kind === 'row' ? { row: hit.line, column: columns } : { row: rows, column: hit.line }, add, whole)
  }
  readonly move = (event: Press): void => {
    const view = this.#view, { panes } = view, at = pointIn(event.currentTarget, event), sheet = event.currentTarget
    if (panes === undefined || this.#isOther(event)) return
    if (this.#going === undefined) { this.#over(at, sheet, panes); return }
    this.#last = at
    this.#goOn(at, event.altKey || event.ctrlKey, event.shiftKey)
    const outside = at.x < panes.heads.x || at.y < panes.heads.y || at.x > panes.width || at.y > panes.height, { doing } = view.state
    if (outside && this.#pulling === undefined && !(doing.kind === 'dragging' && (doing.drag.kind === 'size' || doing.drag.kind === 'object'))) this.#pulling = view.lifetime.every(40, () => { this.#pull(event.altKey) })
    else if (!outside) { this.#pulling?.(); this.#pulling = undefined }
  }
  #pull(copy: boolean): void {
    const { panes } = this.#view, at = this.#last
    if (panes === undefined || at === undefined) return
    const past = (x: number, from: number, to: number): number => (x < from ? x - from : x > to ? x - to : 0), head = this.#wholeLines(), dx = head === 'rows' ? 0 : past(at.x, panes.heads.x, panes.width), dy = head === 'columns' ? 0 : past(at.y, panes.heads.y, panes.height)
    this.#view.scrollBy({ x: Math.max(0, panes.x + dx * 0.6), y: Math.max(0, panes.y + dy * 0.6) })
    this.#goOn(at, copy)
  }
  #wholeLines(): 'rows' | 'columns' | 'cells' { const { whole } = this.#going?.kind === 'point' ? this.#going : currentPick(this.#view.state.choice); return whole === 'rows' || whole === 'columns' ? whole : 'cells' }
  #goOn(at: Point, copy: boolean, keep = false): void {
    const view = this.#view, { panes, ground } = view, { doing } = view.state
    if (panes === undefined || this.#going === undefined) return
    const inside = { x: Math.max(panes.heads.x, Math.min(at.x, panes.width - 1)), y: Math.max(panes.heads.y, Math.min(at.y, panes.height - 1)) }, spot = spotNear(panes, inside.x, inside.y), lines = this.#wholeLines(), far = lines === 'rows' ? { row: spot.row, column: ground.columns } : lines === 'columns' ? { row: ground.rows, column: spot.column } : spot
    if (this.#going.kind === 'point') { pointAt(view, this.#going.from, far, false, this.#going.whole); return }
    if (doing.kind !== 'dragging') return
    const { drag } = doing
    if (drag.kind === 'size') view.send({ kind: 'dragOn', with: { kind: 'along', now: drag.of === 'rows' ? at.y : at.x } })
    else if (drag.kind === 'object') view.send({ kind: 'dragOn', with: { kind: 'over', spot: { row: at.y, column: at.x }, keep } })
    else view.send({ kind: 'dragOn', with: { kind: 'over', spot: drag.kind === 'select' ? far : spot, copy } })
  }
  readonly up = (event: Press): void => {
    if (this.#isOther(event)) return
    const view = this.#view, { doing } = view.state, going = this.#going
    this.#going = undefined
    this.#finger = undefined
    this.#pulling?.()
    this.#pulling = undefined
    if (event.currentTarget.hasPointerCapture(event.pointerId)) event.currentTarget.releasePointerCapture(event.pointerId)
    if (going?.kind !== 'drag' || doing.kind !== 'dragging') return
    view.send({ kind: 'drop' })
    this.#done(doing.drag, { since: going.since })
  }
  readonly lost = (event: Press): void => { if (this.#finger !== event.pointerId) return; this.#finger = undefined; this.#going = undefined; this.#pulling?.(); this.#pulling = undefined; if (this.#view.state.doing.kind === 'dragging') this.#view.send({ kind: 'cancel' }) }
  #done(drag: Dragging, begun: { readonly since: number }): void {
    const view = this.#view, { panes, ground } = view
    if (drag.kind === 'select') { if (!sameSpot(drag.to, currentPick(view.state.choice).to)) view.send({ kind: 'choose', with: { kind: 'reach', to: drag.to } }); return }
    if (panes === undefined) return
    if (drag.kind === 'size') {
      if (Math.abs(drag.now - drag.began) < 1) return
      const picked = boxOfPick(currentPick(view.state.choice)), many = currentPick(view.state.choice).whole === drag.of && (drag.of === 'rows' ? drag.line >= picked.fromRow && drag.line <= picked.toRow : drag.line >= picked.fromColumn && drag.line <= picked.toColumn)
      view.edit([setSize(drag.of, addressOfBox(view, many ? picked : oneBox({ row: drag.line, column: drag.line }), drag.of), Math.round(sizedTo(drag) / panes.zoom) * 0.75)], drag.of === 'rows' ? 'Set the row height' : 'Set the column width', begun)
    } else if (drag.kind === 'fill') {
      const filled = fillBox(drag)
      if (filled === undefined) return
      const whole = { fromRow: Math.min(drag.of.fromRow, filled.box.fromRow), toRow: Math.max(drag.of.toRow, filled.box.toRow), fromColumn: Math.min(drag.of.fromColumn, filled.box.fromColumn), toColumn: Math.max(drag.of.toColumn, filled.box.toColumn) }, down = filled.way === 'down' || filled.way === 'up'
      const from = down ? drag.of.toRow - drag.of.fromRow + 1 : drag.of.toColumn - drag.of.fromColumn + 1
      view.edit([fillCells(addressOfBox(view, whole), filled.way, this.#goesOn(drag.of) ? 'series' : 'copy', from)], 'Fill cells', { ...begun, lands: this.#filledWith(whole) })
    } else if (drag.kind === 'move') {
      const to = movedBox(drag)
      if (to.fromRow === drag.of.fromRow && to.fromColumn === drag.of.fromColumn || to.toRow > ground.rows || to.toColumn > ground.columns) return
      const { whole } = currentPick(view.state.choice), lines = whole === 'sheet' ? 'rows' : whole, from = addressOfBox(view, drag.of, lines), at = lines === 'cells' ? addressOfBox(view, oneBox({ row: to.fromRow, column: to.fromColumn })) : addressOfBox(view, { ...to, toRow: to.fromRow, toColumn: to.fromColumn }, lines)
      const first = { row: to.fromRow, column: to.fromColumn }
      view.edit([drag.copy ? copyCells(from, at) : moveCells(from, at)], drag.copy ? 'Copy cells' : 'Move cells', { ...begun, lands: { active: first, picks: [{ from: first, to: { row: to.toRow, column: to.toColumn }, whole }], current: 0 } })
    } else this.#placeObject(drag, panes, begun)
  }
  #goesOn(box: { readonly fromRow: number; readonly toRow: number; readonly fromColumn: number; readonly toColumn: number }): boolean {
    const { ground } = this.#view, cell = ground.cellAt(box.fromRow, box.fromColumn)
    return cell?.formula === undefined && (box.fromRow !== box.toRow || box.fromColumn !== box.toColumn || typeof cell?.typed === 'string' && /\d|^(mon|tue|wed|thu|fri|sat|sun|jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)/i.test(cell.typed) || typeof cell?.typed === 'number' && /[dy]/i.test(this.#view.book.style(cell.style).numberFormat.replace(/"[^"]*"/g, '')))
  }
  #placeObject(drag: Extract<Dragging, { readonly kind: 'object' }>, panes: Panes, { since }: { readonly since: number }): void {
    const placed = this.#view.measured().marks.drawings.find((d) => d.drawing.id === drag.id), x = (drag.now.column - drag.began.column) / panes.scale, y = (drag.now.row - drag.began.row) / panes.scale
    if (placed !== undefined && Math.abs(x) + Math.abs(y) >= 1.5) this.#view.drawings.place(drag.id, reshaped(placed.frame, { edge: drag.edge, keep: drag.keep, x, y }), isInsideEdge(drag.edge) ? 'Move a drawing' : 'Resize a drawing', since)
  }
  #fold(of: 'rows' | 'columns', group: Group): void { this.#view.edit([setGroup(of, addressOfBox(this.#view, of === 'rows' ? { fromRow: group.from, toRow: group.to, fromColumn: 1, toColumn: 1 } : { fromRow: 1, toRow: 1, fromColumn: group.from, toColumn: group.to }, of), { closed: !group.folded })], group.folded ? 'Open a group' : 'Close a group') }
  #over(at: Point, sheet: HTMLElement, panes: Panes): void {
    const hit = hitAt(panes, at.x, at.y), grip = this.#grip(at, hit), typing = fieldOf(this.#view.state) !== undefined
    sheet.style.cursor = hit.kind === 'row' || hit.kind === 'column' ? (hit.edge !== undefined && !typing && this.#view.canEdit ? (hit.kind === 'row' ? 'row-resize' : 'col-resize') : 'default') : hit.kind !== 'cell' || grip.kind === 'button' || grip.kind === 'list' ? 'default' : grip.kind === 'fill' ? 'crosshair' : grip.kind === 'move' ? 'move' : grip.kind === 'object' ? edgeCursor(grip.edge) : 'cell'
    this.#view.explain(hit.kind === 'cell' && grip.kind !== 'button' ? explain(this.#view, hit.spot) : undefined)
  }
  readonly left = ({ relatedTarget }: PointerEvent<HTMLElement>): void => { if (!(relatedTarget instanceof Element) || relatedTarget.closest('.ao-explained') === null) this.#view.explain(undefined) }
  readonly twice = (event: MouseEvent<HTMLElement>): void => {
    const view = this.#view, { panes } = view, at = pointIn(event.currentTarget, event)
    if (panes === undefined || at.x > panes.width || at.y > panes.height) return
    const hit = hitAt(panes, at.x, at.y), grip = this.#grip(at, hit)
    if (hit.kind === 'cell' && grip.kind === 'fill') { this.#fillToEnd(); return }
    if (grip.kind === 'object' && hit.kind === 'cell') {
      const chosen = view.drawings.chosen
      if (chosen?.drawing.id === grip.id && chosen.drawing.kind === 'chart') {
        const screen = this.#onScreen(panes, chosen.frame, hit.spot), made = view.measured().metrics.objects.of(chosen.drawing, chosen.frame)
        if (typeof made !== 'string') view.chooseDrawing(grip.id, chartTargetAt(made.targets ?? [], { x: (at.x - screen.x) / panes.scale, y: (at.y - screen.y) / panes.scale }))
      }
      if (view.panel !== 'drawing') view.openPanel('drawing')
    }
    if (hit.kind === 'cell' && grip.kind !== 'object' && grip.kind !== 'button' && fieldOf(view.state) === undefined) view.typing.typeIn(undefined, 'cell')
    if ((hit.kind === 'row' || hit.kind === 'column') && hit.edge !== undefined && view.canEdit) {
      const of = hit.kind === 'row' ? 'rows' : 'columns', picked = boxOfPick(currentPick(view.state.choice)), many = currentPick(view.state.choice).whole === of
      view.edit([setSize(of, addressOfBox(view, many ? picked : oneBox({ row: hit.edge, column: hit.edge }), of), 'fit')], 'Fit to what is in the cells')
    }
  }
  #fillToEnd(): void {
    const view = this.#view, { ground } = view, box = boxOfPick(currentPick(view.state.choice)), beside = box.fromColumn > 1 && ground.filled(box.toRow + 1, box.fromColumn - 1) ? box.fromColumn - 1 : ground.filled(box.toRow + 1, box.toColumn + 1) ? box.toColumn + 1 : undefined
    if (beside === undefined) return
    let last = box.toRow + 1
    while (last < ground.used.rows && ground.filled(last + 1, beside)) last++
    view.edit([fillCells(addressOfBox(view, { ...box, toRow: last }), 'down', this.#goesOn(box) ? 'series' : 'copy', box.toRow - box.fromRow + 1)], 'Fill down', { lands: this.#filledWith({ ...box, toRow: last }) })
  }
  #filledWith(box: Box): Choice { return { active: this.#view.state.choice.active, picks: [{ from: { row: box.fromRow, column: box.fromColumn }, to: { row: box.toRow, column: box.toColumn }, whole: 'cells' }], current: 0 } }
  readonly menu = (event: MouseEvent<HTMLElement>): void => {
    const view = this.#view, { panes } = view, at = pointIn(event.currentTarget, event)
    event.preventDefault()
    if (panes === undefined || fieldOf(view.state) !== undefined || questionShown(view.state) !== undefined) return
    const hit = hitAt(panes, at.x, at.y), grip = this.#grip(at, hit), { choice } = view.state, { rows, columns } = view.ground, where = { x: event.clientX, y: event.clientY }
    if (grip.kind === 'object') { view.chooseDrawing(grip.id); view.openMenu({ of: 'drawing', id: grip.id, ...where }); return }
    if (hit.kind === 'cell') { if (!choice.picks.some((pick) => isInside(boxOfPick(pick), hit.spot))) view.send({ kind: 'choose', with: { kind: 'pick', at: hit.spot } }); view.openMenu({ of: 'cells', id: '', ...where }) }
    if (hit.kind === 'row' || hit.kind === 'column') {
      const isRow = hit.kind === 'row', of = isRow ? 'rows' : 'columns', inside = choice.picks.some((pick) => { const box = boxOfPick(pick); return pick.whole === of && (isRow ? hit.line >= box.fromRow && hit.line <= box.toRow : hit.line >= box.fromColumn && hit.line <= box.toColumn) })
      if (!inside) view.send({ kind: 'choose', with: { kind: 'pick', at: isRow ? { row: hit.line, column: 1 } : { row: 1, column: hit.line }, to: isRow ? { row: hit.line, column: columns } : { row: rows, column: hit.line }, whole: of } })
      view.openMenu({ of, id: '', ...where })
    }
  }
}
