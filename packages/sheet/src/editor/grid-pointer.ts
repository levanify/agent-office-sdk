import type { MouseEvent, PointerEvent } from 'react'
import { pointIn, type Stop } from '@office/draw/editor'
import { chartTargetAt } from '@office/draw'
import { turnCheckbox } from './checkbox-here.ts'
import { explain } from './explaining.ts'
import { fillToEnd, finishDrag, foldGroup } from './finished-drag.ts'
import { gripAt, onScreen, oneBox, type Grip, type Point } from './grips.ts'
import { wholeMerges } from './ground.ts'
import { openList, pointAt } from './grid-keys.ts'
import { addressOfBox } from './command-edits.ts'
import { selectAll } from './commands.ts'
import { hitAt, spotNear, type Hit, type Panes } from './panes.ts'
import { openMenuAt } from './pointed-menu.ts'
import { setSize } from './raw-edits.ts'
import { edgeCursor } from './reshaping.ts'
import type { SheetView } from './sheet-view.ts'
import { boxOfPick, currentPick, sameSpot, type Spot } from './states/choosing.ts'
import type { Dragging } from './states/dragging.ts'
import { fieldOf, questionShown } from './states/sheet-editor.ts'
import { mayPoint } from './states/typing.ts'

type Press = PointerEvent<HTMLElement>
type Going =
  | { readonly kind: 'drag'; readonly since: number }
  | { readonly kind: 'point'; readonly from: Spot; readonly whole: 'cells' | 'rows' | 'columns' }
  | undefined

export class GridPointer {
  readonly #view: SheetView
  #going: Going
  #finger: number | undefined
  #last: Point | undefined
  #pulling: Stop | undefined
  #pressed: { readonly kind: 'button' | 'list' | 'checkbox'; readonly spot: Spot } | undefined
  constructor(view: SheetView) {
    this.#view = view
  }

  readonly down = (event: Press): void => {
    const view = this.#view,
      { panes, state } = view,
      at = pointIn(event.currentTarget, event)
    if (
      panes === undefined ||
      event.button > 0 ||
      at.x > panes.width ||
      at.y > panes.height ||
      questionShown(state) !== undefined
    )
      return
    event.preventDefault()
    if (this.#isOther(event)) return
    this.#pressed = undefined
    view.takeKeys()
    view.forgetTab()
    const hit = hitAt(panes, at.x, at.y),
      field = fieldOf(state),
      add = event.ctrlKey || event.metaKey
    this.#last = at
    if (field !== undefined) {
      if (mayPoint(field) && hit.kind !== 'corner' && hit.kind !== 'groups') {
        this.#hold(event)
        this.#point(hit, add)
        return
      }
      view.typing.finish()
      if (fieldOf(view.state) !== undefined || questionShown(view.state) !== undefined) return
    }
    const grip = gripAt(this.#view, at, hit)
    if (grip.kind !== 'object') view.chooseDrawing(undefined)
    if ((grip.kind === 'button' || grip.kind === 'list' || grip.kind === 'checkbox') && hit.kind === 'cell') {
      if (grip.kind !== 'list') view.choose({ from: hit.spot, to: hit.spot, whole: 'cells' })
      this.#pressed = { kind: grip.kind, spot: hit.spot }
      return
    }
    if (grip.kind === 'group') {
      foldGroup(this.#view, grip.of, grip.group)
      return
    }
    if (hit.kind === 'corner') {
      selectAll(view)
      return
    }
    if (hit.kind === 'groups') return
    this.#hold(event)
    const drag = this.#begin(at, hit, grip, event.shiftKey, add)
    if (drag === undefined) return
    this.#going = { kind: 'drag', since: view.begun.since }
    view.send({ kind: 'drag', drag })
  }
  #hold(event: Press): void {
    this.#finger = event.pointerId
    event.currentTarget.setPointerCapture(event.pointerId)
  }
  #isOther({ pointerId }: Press): boolean {
    return this.#finger !== undefined && this.#finger !== pointerId
  }
  #begin(
    at: Point,
    hit: Extract<Hit, { readonly kind: 'cell' | 'row' | 'column' }>,
    grip: Grip,
    extend: boolean,
    add: boolean,
  ): Dragging | undefined {
    const view = this.#view,
      { choice } = view.state,
      pick = currentPick(choice),
      { rows, columns } = view.ground
    if (grip.kind === 'object') {
      view.chooseDrawing(grip.id)
      return view.canEdit
        ? {
            kind: 'object',
            id: grip.id,
            began: { row: at.y, column: at.x },
            now: { row: at.y, column: at.x },
            edge: grip.edge,
            keep: false,
          }
        : undefined
    }
    if (hit.kind === 'cell') {
      if (grip.kind === 'fill')
        return {
          kind: 'fill',
          of: wholeMerges(view.ground, boxOfPick(pick)),
          to: { row: boxOfPick(pick).toRow, column: boxOfPick(pick).toColumn },
        }
      if (grip.kind === 'move' && !extend && !add)
        return {
          kind: 'move',
          of: wholeMerges(view.ground, boxOfPick(pick)),
          from: hit.spot,
          to: hit.spot,
          copy: false,
        }
      if (extend) view.send({ kind: 'choose', with: { kind: 'reach', to: hit.spot, whole: 'cells' } })
      else {
        const merge = view.ground.mergeAt(hit.spot),
          first = merge === undefined ? hit.spot : { row: merge.fromRow, column: merge.fromColumn }
        view.send({ kind: 'choose', with: { kind: add ? 'add' : 'pick', at: first } })
      }
      return { kind: 'select', from: hit.spot, to: currentPick(view.state.choice).to }
    }
    const isRow = hit.kind === 'row',
      of = isRow ? 'rows' : 'columns',
      { panes } = view
    if (hit.edge !== undefined && view.canEdit && panes !== undefined) {
      const lines = isRow ? panes.metrics.rows : panes.metrics.columns
      return {
        kind: 'size',
        of,
        line: hit.edge,
        began: isRow ? at.y : at.x,
        now: isRow ? at.y : at.x,
        size: lines.size(hit.edge) * panes.scale,
      }
    }
    const from = isRow ? { row: hit.line, column: 1 } : { row: 1, column: hit.line },
      to = isRow ? { row: hit.line, column: columns } : { row: rows, column: hit.line }
    if (extend) {
      const { active } = choice
      view.send({
        kind: 'choose',
        with: {
          kind: 'replace',
          choice: {
            active,
            picks: [
              { from: isRow ? { row: active.row, column: 1 } : { row: 1, column: active.column }, to, whole: of },
            ],
            current: 0,
          },
        },
      })
    } else if (add) {
      view.send({ kind: 'choose', with: { kind: 'add', at: from, whole: of } })
      view.send({ kind: 'choose', with: { kind: 'reach', to } })
    } else view.send({ kind: 'choose', with: { kind: 'pick', at: from, to, whole: of } })
    return { kind: 'select', from, to }
  }
  #point(hit: Exclude<Hit, { readonly kind: 'corner' | 'groups' }>, add: boolean): void {
    const { rows, columns } = this.#view.ground,
      whole = hit.kind === 'cell' ? 'cells' : hit.kind === 'row' ? 'rows' : 'columns',
      from =
        hit.kind === 'cell'
          ? hit.spot
          : hit.kind === 'row'
            ? { row: hit.line, column: 1 }
            : { row: 1, column: hit.line }
    this.#going = { kind: 'point', from, whole }
    pointAt(
      this.#view,
      from,
      hit.kind === 'cell'
        ? from
        : hit.kind === 'row'
          ? { row: hit.line, column: columns }
          : { row: rows, column: hit.line },
      add,
      whole,
    )
  }
  readonly move = (event: Press): void => {
    const view = this.#view,
      { panes } = view,
      at = pointIn(event.currentTarget, event),
      sheet = event.currentTarget
    if (panes === undefined || this.#isOther(event)) return
    if (this.#going === undefined) {
      this.#over(at, sheet, panes)
      return
    }
    this.#last = at
    this.#goOn(at, event.altKey || event.ctrlKey, event.shiftKey)
    const outside = at.x < panes.heads.x || at.y < panes.heads.y || at.x > panes.width || at.y > panes.height,
      { doing } = view.state
    if (
      outside &&
      this.#pulling === undefined &&
      !(doing.kind === 'dragging' && (doing.drag.kind === 'size' || doing.drag.kind === 'object'))
    )
      this.#pulling = view.lifetime.every(40, () => {
        this.#pull(event.altKey)
      })
    else if (!outside) {
      this.#pulling?.()
      this.#pulling = undefined
    }
  }
  #pull(copy: boolean): void {
    const { panes } = this.#view,
      at = this.#last
    if (panes === undefined || at === undefined) return
    const past = (x: number, from: number, to: number): number => (x < from ? x - from : x > to ? x - to : 0),
      head = this.#wholeLines(),
      dx = head === 'rows' ? 0 : past(at.x, panes.heads.x, panes.width),
      dy = head === 'columns' ? 0 : past(at.y, panes.heads.y, panes.height)
    this.#view.scrollBy({ x: Math.max(0, panes.x + dx * 0.6), y: Math.max(0, panes.y + dy * 0.6) })
    this.#goOn(at, copy)
  }
  #wholeLines(): 'rows' | 'columns' | 'cells' {
    const { whole } = this.#going?.kind === 'point' ? this.#going : currentPick(this.#view.state.choice)
    return whole === 'rows' || whole === 'columns' ? whole : 'cells'
  }
  #goOn(at: Point, copy: boolean, keep = false): void {
    const view = this.#view,
      { panes, ground } = view,
      { doing } = view.state
    if (panes === undefined || this.#going === undefined) return
    const inside = {
        x: Math.max(panes.heads.x, Math.min(at.x, panes.width - 1)),
        y: Math.max(panes.heads.y, Math.min(at.y, panes.height - 1)),
      },
      spot = spotNear(panes, inside.x, inside.y),
      lines = this.#wholeLines(),
      far =
        lines === 'rows'
          ? { row: spot.row, column: ground.columns }
          : lines === 'columns'
            ? { row: ground.rows, column: spot.column }
            : spot
    if (this.#going.kind === 'point') {
      pointAt(view, this.#going.from, far, false, this.#going.whole)
      return
    }
    if (doing.kind !== 'dragging') return
    const { drag } = doing
    if (drag.kind === 'size')
      view.send({ kind: 'dragOn', with: { kind: 'along', now: drag.of === 'rows' ? at.y : at.x } })
    else if (drag.kind === 'object')
      view.send({ kind: 'dragOn', with: { kind: 'over', spot: { row: at.y, column: at.x }, keep } })
    else view.send({ kind: 'dragOn', with: { kind: 'over', spot: drag.kind === 'select' ? far : spot, copy } })
  }
  readonly up = (event: Press): void => {
    if (this.#isOther(event)) return
    const view = this.#view,
      { doing } = view.state,
      going = this.#going
    this.#going = undefined
    this.#finger = undefined
    this.#pulling?.()
    this.#pulling = undefined
    if (event.currentTarget.hasPointerCapture(event.pointerId))
      event.currentTarget.releasePointerCapture(event.pointerId)
    if (going?.kind !== 'drag' || doing.kind !== 'dragging') return
    view.send({ kind: 'drop' })
    finishDrag(this.#view, doing.drag, { since: going.since })
  }
  readonly clicked = (event: MouseEvent<HTMLElement>): void => {
    const view = this.#view,
      { panes } = view,
      pressed = this.#pressed,
      at = pointIn(event.currentTarget, event)
    this.#pressed = undefined
    if (panes === undefined || pressed === undefined) return
    const hit = hitAt(panes, at.x, at.y)
    if (hit.kind !== 'cell' || !sameSpot(hit.spot, pressed.spot) || gripAt(this.#view, at, hit).kind !== pressed.kind)
      return
    if (pressed.kind === 'checkbox') turnCheckbox(view, hit.spot)
    else openList(view)
  }
  readonly lost = (event: Press): void => {
    if (this.#finger !== event.pointerId) return
    this.#finger = undefined
    this.#going = undefined
    this.#pulling?.()
    this.#pulling = undefined
    if (this.#view.state.doing.kind === 'dragging') this.#view.send({ kind: 'cancel' })
  }
  #over(at: Point, sheet: HTMLElement, panes: Panes): void {
    const hit = hitAt(panes, at.x, at.y),
      grip = gripAt(this.#view, at, hit),
      typing = fieldOf(this.#view.state) !== undefined
    sheet.style.cursor =
      hit.kind === 'row' || hit.kind === 'column'
        ? hit.edge !== undefined && !typing && this.#view.canEdit
          ? hit.kind === 'row'
            ? 'row-resize'
            : 'col-resize'
          : 'default'
        : hit.kind !== 'cell' || grip.kind === 'button' || grip.kind === 'list' || grip.kind === 'checkbox'
          ? 'default'
          : grip.kind === 'fill'
            ? 'crosshair'
            : grip.kind === 'move'
              ? 'move'
              : grip.kind === 'object'
                ? edgeCursor(grip.edge)
                : 'cell'
    this.#view.explain(hit.kind === 'cell' && grip.kind !== 'button' ? explain(this.#view, hit.spot) : undefined)
  }
  readonly left = ({ relatedTarget }: PointerEvent<HTMLElement>): void => {
    if (!(relatedTarget instanceof Element) || relatedTarget.closest('.ao-explained') === null)
      this.#view.explain(undefined)
  }
  readonly twice = (event: MouseEvent<HTMLElement>): void => {
    const view = this.#view,
      { panes } = view,
      at = pointIn(event.currentTarget, event)
    if (panes === undefined || at.x > panes.width || at.y > panes.height) return
    const hit = hitAt(panes, at.x, at.y),
      grip = gripAt(this.#view, at, hit)
    if (hit.kind === 'cell' && grip.kind === 'fill') {
      fillToEnd(view)
      return
    }
    if (grip.kind === 'object' && hit.kind === 'cell') {
      const chosen = view.drawings.chosen
      if (chosen?.drawing.id === grip.id && chosen.drawing.kind === 'chart') {
        const screen = onScreen(panes, chosen.frame, hit.spot),
          made = view.measured().metrics.objects.of(chosen.drawing, chosen.frame)
        if (typeof made !== 'string')
          view.chooseDrawing(
            grip.id,
            chartTargetAt(made.targets ?? [], {
              x: (at.x - screen.x) / panes.scale,
              y: (at.y - screen.y) / panes.scale,
            }),
          )
      }
      if (view.panel !== 'drawing') view.openPanel('drawing')
    }
    if (hit.kind === 'cell' && grip.kind !== 'object' && grip.kind !== 'button' && fieldOf(view.state) === undefined)
      view.typing.typeIn(undefined, 'cell')
    if ((hit.kind === 'row' || hit.kind === 'column') && hit.edge !== undefined && view.canEdit) {
      const of = hit.kind === 'row' ? 'rows' : 'columns',
        picked = boxOfPick(currentPick(view.state.choice)),
        many = currentPick(view.state.choice).whole === of
      view.edit(
        [setSize(of, addressOfBox(view, many ? picked : oneBox({ row: hit.edge, column: hit.edge }), of), 'fit')],
        'Fit to what is in the cells',
      )
    }
  }
  readonly menu = (event: MouseEvent<HTMLElement>): void => {
    event.preventDefault()
    openMenuAt(this.#view, pointIn(event.currentTarget, event), { x: event.clientX, y: event.clientY })
  }
}
