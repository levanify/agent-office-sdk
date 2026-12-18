import type { MouseEvent, PointerEvent } from 'react'
import { openLink, wordAround } from '@office/draw/editor'
import type { Point } from '@office/draw/editor'
import { gripAt } from './grips.ts'
import type { DocView } from './doc-view.ts'
import { frameOnDesk, pointOnPage } from './desk.ts'
import { pictureFacts, picturesOnPage, type PictureHere } from './pictures-on-page.ts'
import { setPosition, setTableLayout } from './raw-edits.ts'
import { questionShown } from './states/document-editor.ts'
import { widthsAfter, type Dragging } from './states/dragging.ts'
import { borderAt, cellsOnPage, widthsIn } from './table-places.ts'
import { linkAt } from './link-target.ts'
import { roomAt } from '../model/measures.ts'
import { readBlockId } from '../model/ids.ts'

type Near = Pick<MouseEvent, 'clientX' | 'clientY'>
const inside = ({ frame }: PictureHere, { x, y }: Point): boolean => x >= frame.x && x <= frame.x + frame.width && y >= frame.y && y <= frame.y + frame.height
export class DeskPointer {
  readonly #view: DocView
  #held = false
  constructor(view: DocView) { this.#view = view }
  #point(event: Near): Point | undefined { const { live } = this.#view; return live === undefined ? undefined : pointOnPage(live, this.#view.inScroller(event)) }
  #picture(at: Point): PictureHere | undefined { return picturesOnPage(this.#view.pages, at.page).findLast((p) => inside(p, at)) }
  #drag(event: Near, at: Point): { readonly drag: Dragging; readonly cursor: string } | undefined {
    const { state, canEdit, live, pages, doc } = this.#view
    if (!canEdit || live === undefined) return undefined
    const reach = 4 / live.scale, chosen = state.picture === undefined ? undefined : picturesOnPage(pages, at.page).find((p) => p.address === state.picture), on = chosen === undefined ? undefined : frameOnDesk(live, at.page, chosen.frame)
    const here = this.#view.inScroller(event), grip = chosen === undefined || on === undefined || pictureFacts(doc, chosen.address)?.locked === true ? undefined : gripAt(on, { x: here.x + live.x, y: here.y + live.y }, 7)
    if (chosen !== undefined && grip !== undefined) return { drag: { kind: 'size', picture: chosen.address, page: at.page, grip: { across: grip.across, down: grip.down }, was: chosen.frame, from: at, now: chosen.frame }, cursor: grip.cursor }
    if (chosen?.floating === true && inside(chosen, at)) return { drag: { kind: 'move', picture: chosen.address, page: at.page, was: chosen.frame, from: at, now: chosen.frame }, cursor: 'move' }
    const border = borderAt(cellsOnPage(pages, at.page), at.x, at.y, reach), id = readBlockId(border?.table)
    if (border === undefined || id === undefined) return undefined
    return { drag: { kind: 'column', table: border.table, page: at.page, column: border.column, widths: widthsIn(doc, border.table), room: roomAt(doc, id).width, from: border.x, by: 0 }, cursor: 'col-resize' }
  }
  readonly grab = (event: PointerEvent<HTMLElement>): void => {
    const view = this.#view, at = this.#point(event), started = event.button !== 0 || at === undefined || event.detail > 1 || questionShown(view.state) !== undefined || this.#onBars(event) ? undefined : this.#drag(event, at)
    this.#held = started !== undefined
    if (started === undefined) return
    view.writing.writer.settle()
    event.currentTarget.setPointerCapture(event.pointerId)
    view.send({ kind: 'drag', drag: started.drag })
  }
  #onBars(event: Near): boolean { const { x, y } = this.#view.inScroller(event), { live } = this.#view; return live === undefined || x > live.width || y > live.height }
  readonly letGo = (): void => { const { drag } = this.#view.state; this.#view.send({ kind: 'drop' }); if (drag !== undefined) this.#let(drag) }
  readonly lost = (): void => { this.#held = false; this.#view.send({ kind: 'drop' }) }
  readonly down = (event: MouseEvent<HTMLElement>): void => {
    const view = this.#view, at = this.#point(event)
    if (event.button !== 0 || questionShown(view.state) !== undefined || this.#onBars(event)) return
    if (view.notice !== undefined) view.say(undefined)
    if (this.#held) { event.preventDefault(); view.takeKeys(); return }
    const picture = at === undefined || event.shiftKey ? undefined : this.#picture(at)
    if (picture !== undefined) {
      event.preventDefault()
      view.writing.writer.settle()
      view.chooseNear(picture)
      if (event.detail === 2 && view.panel !== 'picture') view.openPanel('picture')
      view.takeKeys()
      return
    }
    if (view.state.picture !== undefined) view.send({ kind: 'choosePicture', picture: undefined })
    const spot = at === undefined ? undefined : view.writing.text().spotAt(at), link = spot === undefined ? undefined : linkAt(view.doc, spot)
    if (link !== undefined && (event.metaKey || event.ctrlKey || !view.canEdit)) { event.preventDefault(); if (/^(?:https?|mailto|tel):/i.test(link.target)) openLink(link.target); else view.goToBookmark(link.target); return }
    view.writing.down(event)
  }
  #let(drag: Dragging): void {
    const view = this.#view, near = (n: number): number => Math.round(n * 10) / 10
    if (drag.kind === 'column') { if (Math.abs(drag.by) >= 0.5) view.edit([setTableLayout(drag.table, { columnWidths: widthsAfter(drag) })], 'Change the column width'); return }
    const { was, now } = drag
    if (drag.kind === 'move') { if (Math.hypot(now.x - was.x, now.y - was.y) >= 1) view.edit([setPosition([drag.picture], { x: near(now.x), y: near(now.y) })], 'Move a picture'); return }
    if (Math.abs(now.width - was.width) + Math.abs(now.height - was.height) >= 0.5) view.edit([setPosition([drag.picture], { width: near(now.width), height: near(now.height) })], 'Change the size of a picture')
  }
  readonly move = (event: PointerEvent<HTMLElement>): void => {
    const { currentTarget: room } = event, at = this.#point(event), { drag: held } = this.#view.state
    if (held !== undefined) { if (at?.page === held.page) this.#view.send({ kind: 'dragOn', with: { kind: 'to', x: at.x, y: at.y, free: event.shiftKey } }); return }
    if (event.buttons !== 0 || at === undefined) return
    const drag = this.#drag(event, at)?.cursor, cursor = drag ?? (this.#picture(at) !== undefined ? 'default' : this.#onLink(at, event) ? 'pointer' : '')
    if (room.style.cursor !== cursor) room.style.cursor = cursor
  }
  #onLink(at: Point, event: MouseEvent): boolean {
    if (this.#view.canEdit && !event.metaKey && !event.ctrlKey) return false
    const there = this.#view.pages.placeAt(at.page, at.x, at.y)
    return there !== undefined && linkAt(this.#view.doc, { block: there.block, at: there.offset }) !== undefined
  }
  readonly menu = (event: MouseEvent<HTMLElement>): void => {
    event.preventDefault()
    const view = this.#view, at = this.#point(event), picture = at === undefined ? undefined : this.#picture(at), spot = at === undefined ? undefined : view.writing.text().spotAt(at), { writer, text } = view.writing
    writer.settle()
    if (picture !== undefined) view.chooseNear(picture)
    else if (spot !== undefined) {
      const { over } = writer, t = text(), within = !writer.nothingChosen && t.order(over.from.block, spot.block) <= 0 && t.order(spot.block, over.to.block) <= 0 && (spot.block !== over.from.block || spot.at >= over.from.at) && (spot.block !== over.to.block || spot.at <= over.to.at)
      view.send({ kind: 'choosePicture', picture: undefined })
      if (!within) { const word = wordAround(t.textOf(spot.block) ?? '', spot.at); writer.choose({ block: spot.block, at: word.from }, { block: spot.block, at: word.to }) }
    }
    view.openMenu({ of: picture === undefined ? 'text' : 'picture', ...view.pagePoint(view.inScroller(event)) })
  }
  readonly dropped = (files: readonly File[], event: Near): void => { const at = this.#point(event), spot = at === undefined ? undefined : this.#view.writing.text().spotAt(at); this.#view.putFiles(files, spot) }
}
