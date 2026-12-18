import type { FontBook } from '../fonts/font-book.ts'
import type { Instruction, PageDrawing, Paint, Stroke } from '../model/drawing.ts'
import type { Canvas, PathMaker, Surface } from './canvas.ts'
import type { ShownPicture } from './opened-picture.ts'
import { RunPaths } from './run-paths.ts'

type Of<Kind extends Instruction['kind']> = Extract<Instruction, { readonly kind: Kind }>

export class PagePainter<Path extends PathMaker, Picture> {
  readonly #surface: Surface<Path, Picture>
  readonly #runs: RunPaths<Path>
  #alpha = 1
  #around: ShownPicture<Picture> | undefined
  constructor(surface: Surface<Path, Picture>, fonts: FontBook) {
    this.#surface = surface
    this.#runs = new RunPaths(surface.path, fonts)
  }
  readonly page = (context: Canvas<Path, Picture>, page: PageDrawing, scale: number, paper: string | null = '#FFFFFF'): void => {
    context.save()
    context.scale(scale, scale)
    if (paper !== null) { context.fillStyle = paper; context.fillRect(0, 0, page.width, page.height) }
    this.draw(context, page.instructions)
    context.restore()
  }
  readonly draw = (context: Canvas<Path, Picture>, instructions: readonly Instruction[]): void => {
    for (const instruction of instructions) {
      switch (instruction.kind) {
        case 'glyphs': this.#glyphs(context, instruction); break
        case 'path': this.#path(context, instruction); break
        case 'picture': this.#picture(context, instruction); break
        case 'clip':
          context.save()
          context.clip(this.#runs.path(instruction.path), instruction.evenOdd === true ? 'evenodd' : 'nonzero')
          this.draw(context, instruction.inside)
          context.restore()
          break
        case 'group': this.#group(context, instruction); break
        case 'link': break
      }
    }
  }
  #group(context: Canvas<Path, Picture>, { matrix: [a, b, c, d, e, f], opacity, inside }: Of<'group'>): void {
    const before = this.#alpha
    context.save()
    context.transform(a, b, c, d, e, f)
    this.#alpha = before * (opacity ?? 1)
    this.draw(context, inside)
    this.#alpha = before
    context.restore()
  }
  #glyphs(context: Canvas<Path, Picture>, run: Of<'glyphs'>): void {
    const first = run.glyphs[0]
    if (first === undefined) return
    context.globalAlpha = this.#alpha * (run.opacity ?? 1)
    context.fillStyle = run.colour
    context.translate(first.x, first.y)
    context.fill(this.#runs.run(run, first))
    context.translate(-first.x, -first.y)
  }
  #path(context: Canvas<Path, Picture>, { path, fill, stroke, evenOdd }: Of<'path'>): void {
    const box = fill?.kind === 'solid' && stroke === undefined ? boxOf(path) : undefined
    if (box !== undefined && fill?.kind === 'solid') {
      context.globalAlpha = this.#alpha * (fill.opacity ?? 1)
      context.fillStyle = fill.colour
      context.fillRect(box[0], box[1], box[2] - box[0], box[3] - box[1])
      return
    }
    const shape = this.#runs.path(path)
    if (fill !== undefined) {
      context.globalAlpha = this.#alpha * (fill.kind === 'solid' ? fill.opacity ?? 1 : 1)
      context.fillStyle = fill.kind === 'solid' ? fill.colour : gradient(context, fill)
      context.fill(shape, evenOdd === true ? 'evenodd' : 'nonzero')
    }
    if (stroke !== undefined) this.#stroke(context, shape, stroke)
  }
  #stroke(context: Canvas<Path, Picture>, shape: Path, stroke: Stroke): void {
    context.globalAlpha = this.#alpha * (stroke.opacity ?? 1)
    context.strokeStyle = stroke.colour
    context.lineWidth = stroke.width
    context.lineCap = stroke.cap ?? 'butt'
    context.lineJoin = stroke.join ?? 'miter'
    context.setLineDash([...(stroke.dash ?? [])])
    context.stroke(shape)
  }
  #picture(context: Canvas<Path, Picture>, { media, frame, crop, opacity, recolour, tile }: Of<'picture'>): void {
    const found = (this.#around === undefined ? this.#surface.picture(media) : this.#around.inside(media))?.recoloured(recolour)
    if (found === undefined) return
    if (tile !== undefined) { const { picture, mark } = found.tiled(frame, tile); this.#drawing(context, picture, mark, opacity ?? 1); return }
    const { image, width, height } = found
    if (image === undefined) { this.#drawing(context, found, found.placed(frame, crop), opacity ?? 1); return }
    const left = (crop?.left ?? 0) * width, top = (crop?.top ?? 0) * height, shownWidth = width - left - (crop?.right ?? 0) * width, shownHeight = height - top - (crop?.bottom ?? 0) * height
    if (shownWidth <= 0 || shownHeight <= 0) return
    context.globalAlpha = this.#alpha * (opacity ?? 1)
    const inLeft = Math.max(0, left), inTop = Math.max(0, top), inRight = Math.min(width, left + shownWidth), inBottom = Math.min(height, top + shownHeight)
    const across = frame.width / shownWidth, down = frame.height / shownHeight
    context.drawImage(image, inLeft, inTop, inRight - inLeft, inBottom - inTop, frame.x + (inLeft - left) * across, frame.y + (inTop - top) * down, (inRight - inLeft) * across, (inBottom - inTop) * down)
  }
  #drawing(context: Canvas<Path, Picture>, picture: ShownPicture<Picture>, mark: Instruction, opacity: number): void {
    const around = this.#around, before = this.#alpha
    this.#around = picture
    this.#alpha = before * opacity
    this.draw(context, [mark])
    this.#around = around
    this.#alpha = before
  }
}
function boxOf(path: string): readonly [number, number, number, number] | undefined {
  const found = /^M(-?[\d.]+) (-?[\d.]+)H(-?[\d.]+)V(-?[\d.]+)H(-?[\d.]+)Z$/.exec(path)
  return found === null || found[1] !== found[5] ? undefined : [Number(found[1]), Number(found[2]), Number(found[3]), Number(found[4])]
}
function gradient<Path, Picture>(context: Canvas<Path, Picture>, paint: Exclude<Paint, { readonly kind: 'solid' }>): unknown {
  const made = paint.kind === 'linear' ? context.createLinearGradient(paint.from[0], paint.from[1], paint.to[0], paint.to[1]) : context.createRadialGradient(paint.centre[0], paint.centre[1], 0, paint.centre[0], paint.centre[1], paint.radius)
  for (const stop of paint.stops) made.addColorStop(Math.min(1, Math.max(0, stop.at)), withOpacity(stop.colour, stop.opacity ?? 1))
  return made
}
export function withOpacity(colour: string, opacity: number): string {
  if (opacity >= 1 || !/^#[0-9a-f]{6}$/i.test(colour)) return colour
  const part = Math.round(Math.max(0, opacity) * 255)
  return `${colour}${part.toString(16).padStart(2, '0')}`
}
