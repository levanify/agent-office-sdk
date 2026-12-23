import { isRefusal, refuse, type Refusal } from '@office/core'
import { coveredOf, mayOpen, type Cut, type FontBook, type Frame, type Instruction, type Paint } from '@office/draw'
import type PDFDocument from 'pdfkit'
import type { PdfColour, PdfImage } from 'pdfkit'
import { faultOfPng } from './broken-png.ts'
import { inPdfKind, type ReadyPicture, type ReadyPictures } from './drawn-pictures.ts'
import { innerName } from './pdf-places.ts'

type Of<Kind extends Instruction['kind']> = Extract<Instruction, { readonly kind: Kind }>
const short = (n: number): string => {
  const text = (Math.round(n * 1000) / 1000).toString()
  return text.includes('e') ? '0' : text
}
const hex = (n: number): string => n.toString(16).padStart(4, '0')
export type Cutting = (picture: ReadyPicture, cut: Cut) => Uint8Array | undefined
const whole: Readonly<Cut> = { left: 0, top: 0, right: 0, bottom: 0 }

const damaged = 'A damaged picture is left out of the PDF'
export class PdfPainter {
  readonly #document: PDFDocument
  readonly #fonts: FontBook
  readonly #pictures: ReadyPictures
  readonly #opened = new Map<ReadyPicture, PdfImage | undefined>()
  readonly #notes = new Set<string>()
  readonly #cut: Cutting
  readonly #leadsTo: (name: string) => boolean
  readonly #parts = new Map<ReadyPicture, Map<string, PdfImage | undefined>>()
  #around: ReadyPicture | undefined
  #alpha = 1
  constructor(
    document: PDFDocument,
    fonts: FontBook,
    pictures: ReadyPictures,
    cut: Cutting,
    leadsTo: (name: string) => boolean,
  ) {
    this.#document = document
    this.#fonts = fonts
    this.#pictures = pictures
    this.#cut = cut
    this.#leadsTo = leadsTo
  }
  get notes(): ReadonlySet<string> {
    return this.#notes
  }
  readonly draw = (instructions: readonly Instruction[]): void => {
    for (const instruction of instructions) {
      switch (instruction.kind) {
        case 'glyphs':
          this.#glyphs(instruction)
          break
        case 'path':
          this.#path(instruction)
          break
        case 'picture':
          this.#picture(instruction)
          break
        case 'clip':
          this.#document
            .save()
            .path(instruction.path)
            .clip(instruction.evenOdd === true ? 'even-odd' : 'non-zero')
          this.draw(instruction.inside)
          this.#document.restore()
          break
        case 'group':
          this.#group(instruction)
          break
        case 'link':
          this.#link(instruction)
          break
      }
    }
  }
  #link({ frame: { x, y, width, height }, to }: Of<'link'>): void {
    const name = innerName(to)
    if (mayOpen(to)) this.#document.link(x, y, width, height, to)
    else if (name !== undefined && this.#leadsTo(name)) this.#document.goTo(x, y, width, height, name)
  }
  #group({ matrix, opacity, inside }: Of<'group'>): void {
    const before = this.#alpha
    this.#document.save().transform(...matrix)
    this.#alpha = before * (opacity ?? 1)
    this.draw(inside)
    this.#alpha = before
    this.#document.restore()
  }
  #glyphs({ font: key, size, colour, opacity, text, glyphs }: Of<'glyphs'>): void {
    const face = this.#fonts.face(key),
      font = this.#document.font(face.bytes)._font
    let out = '',
      line: number | undefined,
      pen = 0
    const close = (): void => {
      if (line !== undefined) out += '] TJ '
    }
    glyphs.forEach((glyph) => {
      const id = font.subset.includeGlyph(glyph.id),
        width = face.advanceOf(glyph.id) * 1000
      font.widths[id] ??= width / face.squeeze
      if (font.unicode[id] === undefined) {
        const end = glyphs.reduce((least, g) => (g.from > glyph.from ? Math.min(least, g.from) : least), text.length)
        font.unicode[id] = Array.from(text.slice(glyph.from, end), (c) =>
          c === '\u00a0' ? 32 : (c.codePointAt(0) ?? 32),
        )
      }
      if (line !== glyph.y) {
        close()
        out += `${short(face.squeeze)} 0 0 -1 ${short(glyph.x)} ${short(glyph.y)} Tm [`
        line = glyph.y
        pen = glyph.x
      }
      const off = (((pen - glyph.x) / size) * 1000) / face.squeeze
      if (Math.abs(off) > 0.5) {
        out += `${short(off)} `
        pen = glyph.x
      }
      out += `<${hex(id)}> `
      pen += (width * size) / 1000
    })
    if (line === undefined) return
    close()
    this.#document.page.fonts[font.id] ??= font.ref()
    this.#document
      .fillColor(colour, this.#alpha * (opacity ?? 1))
      .addContent(`BT /${font.id} ${short(size)} Tf ${out}ET`)
  }
  #path({ path, fill, stroke, evenOdd }: Of<'path'>): void {
    if (fill !== undefined)
      this.#document
        .path(path)
        .fillOpacity(this.#alpha * (fill.kind === 'solid' ? (fill.opacity ?? 1) : 1))
        .fill(this.#paint(fill), evenOdd === true ? 'even-odd' : 'non-zero')
    if (stroke === undefined) return
    const { colour, width, dash, cap, join, opacity } = stroke
    this.#document
      .path(path)
      .lineWidth(width)
      .lineCap(cap ?? 'butt')
      .lineJoin(join ?? 'miter')
      .strokeOpacity(this.#alpha * (opacity ?? 1))
    if (dash !== undefined && dash.some((d) => d > 0)) this.#document.dash(dash.map((d) => Math.max(0.001, d)))
    else this.#document.undash()
    this.#document.stroke(colour)
  }
  #paint(paint: Paint): PdfColour {
    if (paint.kind === 'solid') return paint.colour
    const made =
      paint.kind === 'linear'
        ? this.#document.linearGradient(paint.from[0], paint.from[1], paint.to[0], paint.to[1])
        : this.#document.radialGradient(
            paint.centre[0],
            paint.centre[1],
            0,
            paint.centre[0],
            paint.centre[1],
            paint.radius,
          )
    for (const { at, colour, opacity } of paint.stops)
      made.stop(Math.min(1, Math.max(0, at)), colour, (opacity ?? 1) * this.#alpha)
    return made
  }
  #image(picture: ReadyPicture): PdfImage | undefined {
    if (this.#opened.has(picture)) return this.#opened.get(picture)
    const made = this.#embedded(inPdfKind(picture) ?? this.#redrawn(picture))
    this.#opened.set(picture, made)
    return made
  }
  #redrawn(picture: ReadyPicture): Uint8Array | undefined {
    const { bytes } = picture
    return bytes !== undefined && isRefusal(faultOfPng(bytes)) ? undefined : this.#cut(picture, whole)
  }
  #embedded(bytes: Uint8Array | undefined): PdfImage | undefined {
    const made = bytes === undefined ? refuse('invalid', damaged) : this.#readByPdfkit(bytes)
    if (!isRefusal(made)) return made
    this.#notes.add(made.message)
    return undefined
  }
  #readByPdfkit(bytes: Uint8Array): PdfImage | Refusal {
    let image: PdfImage | undefined
    try {
      image = this.#document.openImage(bytes)
      image.embed(this.#document)
      return image
    } catch {
      image?.obj?.end()
      return refuse('invalid', damaged)
    }
  }
  #drawing(picture: ReadyPicture, mark: Instruction, opacity: number): void {
    const around = this.#around,
      before = this.#alpha
    this.#around = picture
    this.#alpha = before * opacity
    this.draw([mark])
    this.#around = around
    this.#alpha = before
  }
  #picture({ media, frame, crop, opacity, recolour, tile }: Of<'picture'>): void {
    const ready = (this.#around === undefined ? this.#pictures.get(media) : this.#around.inside(media))?.recoloured(
      recolour,
    )
    if (ready === undefined || frame.width <= 0 || frame.height <= 0) return
    if (tile !== undefined) {
      const { picture, mark } = ready.tiled(frame, tile)
      this.#drawing(picture, mark, opacity ?? 1)
      return
    }
    const { inside, rest } = coveredOf(crop ?? whole),
      part = Object.values(inside).some((side) => side > 0) ? this.#part(ready, inside) : undefined
    if (part !== undefined) {
      this.#placed(part, frame, rest, opacity)
      return
    }
    if (ready.image === undefined) {
      this.#drawing(ready, ready.placed(frame, crop), opacity ?? 1)
      return
    }
    const image = this.#image(ready)
    if (image !== undefined) this.#placed(image, frame, rest, opacity)
  }
  #part(ready: ReadyPicture, inside: Cut): PdfImage | undefined {
    const known = this.#parts.get(ready) ?? new Map<string, PdfImage | undefined>(),
      key = JSON.stringify(inside)
    if (!known.has(key)) {
      const cut = this.#cut(ready, inside)
      known.set(key, cut === undefined ? undefined : this.#embedded(cut))
    }
    this.#parts.set(ready, known)
    return known.get(key)
  }
  #placed(image: PdfImage, frame: Frame, { left, top, right, bottom }: Cut, opacity: number | undefined): void {
    const width = frame.width / Math.max(0.0001, 1 - left - right),
      height = frame.height / Math.max(0.0001, 1 - top - bottom)
    this.#document
      .save()
      .path(`M${frame.x} ${frame.y}H${frame.x + frame.width}V${frame.y + frame.height}H${frame.x}Z`)
      .clip()
      .fillOpacity(this.#alpha * (opacity ?? 1))
    this.#document.image(image, frame.x - left * width, frame.y - top * height, { width, height })
    this.#document.restore()
  }
}
