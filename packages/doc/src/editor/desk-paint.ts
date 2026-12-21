import { PagePainter } from '@office/draw'
import { surfaceOf } from '@office/draw/editor'
import { deskColours as colours } from './desk-colours.data.ts'
import { pagesSeen, type Desk } from './desk.ts'
import type { DocView, PaintOn } from './doc-view.ts'
import { MarksPaint } from './marks-paint.ts'
import type { LaidPages } from './page-source.ts'

export class DeskPaint implements PaintOn {
  readonly #marks = new MarksPaint()
  #painter: PagePainter<Path2D, CanvasImageSource> | undefined
  #last: readonly unknown[] = []
  readonly pages = (view: DocView, canvas: HTMLCanvasElement, desk: Desk, laid: LaidPages): void => {
    const seen = pagesSeen(desk).map((place) => ({ place, drawing: laid.page(place.index) })), key = [canvas, view.continuous, desk.x, desk.y, desk.width, desk.height, desk.wide, desk.scale, desk.sharpness, view.pictures.epoch, ...seen.flatMap((s) => [s.place.index, s.place.top, s.drawing])]
    if (key.length === this.#last.length && key.every((x, i) => x === this.#last[i])) return
    const surface = surfaceOf(canvas)
    if (surface === undefined) return
    const { context, width, height } = surface, hair = 1 / desk.sharpness
    this.#painter ??= new PagePainter({ path: (path) => new Path2D(path), picture: view.pictures.picture }, view.fonts)
    this.#last = key
    context.globalAlpha = 1
    context.fillStyle = view.continuous ? colours.paper : colours.desk
    context.fillRect(0, 0, width, height)
    for (const { place, drawing } of seen) {
      const x = place.left - desk.x, y = place.top - desk.y
      if (!view.continuous) {
        context.fillStyle = colours.shade
        context.fillRect(x - 1, y + 1, place.width + 2, place.height + 2)
        context.fillStyle = colours.edge
        context.fillRect(x - hair, y - hair, place.width + 2 * hair, place.height + 2 * hair)
        context.fillStyle = colours.paper
        context.fillRect(x, y, place.width, place.height)
      }
      if (drawing === undefined) continue
      context.save()
      context.beginPath()
      context.rect(x, y, place.width, place.height)
      context.clip()
      context.translate(x, y)
      context.scale(desk.scale, desk.scale)
      this.#painter.draw(context, drawing.instructions)
      context.restore()
      context.globalAlpha = 1
    }
  }
  readonly marks = (view: DocView, canvas: HTMLCanvasElement, desk: Desk, laid: LaidPages): void => { this.#marks.draw(view, canvas, desk, laid) }
}
