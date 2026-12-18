import { PagePainter, type Instruction } from '@office/draw'
import { surfaceOf } from '@office/draw/editor'
import type { DeckView, PaintOn } from './deck-view.ts'
import { MarksPaint } from './marks-paint.ts'
import { slideColours as colours } from './slide-colours.data.ts'
import type { Stage } from './stage.ts'

export class SlidePaint implements PaintOn {
  readonly #marks = new MarksPaint()
  #painter: PagePainter<Path2D, CanvasImageSource> | undefined
  #last: readonly unknown[] = []
  #painted = 0
  get painted(): number { return this.#painted }
  readonly page = (view: DeckView, canvas: HTMLCanvasElement, stage: Stage): void => {
    const { page } = view.preview, key = [canvas, page, view.pictures.epoch, stage.x, stage.y, stage.scale, stage.width, stage.height, stage.sharpness]
    if (key.length === this.#last.length && key.every((x, i) => x === this.#last[i])) return
    const surface = surfaceOf(canvas)
    if (surface === undefined) return
    const { context, width, height } = surface, { size } = view.deck, wide = size.width * stage.scale, high = size.height * stage.scale
    this.#last = key
    this.#painted++
    context.globalAlpha = 1
    context.fillStyle = colours.desk
    context.fillRect(0, 0, width, height)
    if (page === undefined) return
    context.fillStyle = colours.shade
    context.fillRect(stage.x - 1, stage.y + 1, wide + 2, high + 2)
    context.fillStyle = colours.edge
    context.fillRect(stage.x - 1 / stage.sharpness, stage.y - 1 / stage.sharpness, wide + 2 / stage.sharpness, high + 2 / stage.sharpness)
    this.paint(view, context, stage, page.instructions, { x: 0, y: 0, width: size.width, height: size.height })
  }
  readonly paint = (view: DeckView, context: CanvasRenderingContext2D, stage: Pick<Stage, 'x' | 'y' | 'scale'>, instructions: readonly Instruction[], within?: { readonly x: number; readonly y: number; readonly width: number; readonly height: number }): void => {
    this.#painter ??= new PagePainter({ path: (path) => new Path2D(path), picture: view.pictures.picture }, view.fonts)
    context.save()
    context.translate(stage.x, stage.y)
    context.scale(stage.scale, stage.scale)
    if (within !== undefined) { context.beginPath(); context.rect(within.x, within.y, within.width, within.height); context.clip() }
    this.#painter.draw(context, instructions)
    context.restore()
    context.globalAlpha = 1
  }
  readonly marks = (view: DeckView, canvas: HTMLCanvasElement, stage: Stage): void => { this.#marks.draw(view, canvas, stage, this.paint) }
}
