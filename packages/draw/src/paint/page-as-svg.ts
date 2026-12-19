import type { FontBook } from '../fonts/font-book.ts'
import type { Instruction, PageDrawing, Paint, Stroke } from '../model/drawing.ts'

type Of<Kind extends Instruction['kind']> = Extract<Instruction, { readonly kind: Kind }>
export type PictureAsLink = (picture: Of<'picture'>) => string | undefined

const short = (n: number): string => String(Number.isFinite(n) ? Math.round(n * 100) / 100 : 0)
const marks = (path: string): string => path.replace(/[^A-Za-z0-9 .,+-]/g, '').replace(/-?(?<!\d)\d*\.\d{3,}/g, (n) => short(Number(n)))
const colour = (said: string): string => (/^#[0-9a-f]{3,8}$/i.test(said) || /^[a-z]+$/i.test(said) ? said : '#000000')
const faded = (name: string, opacity: number): string => (opacity >= 1 ? '' : ` ${name}="${short(Math.max(0, opacity))}"`)
const inPicture = (link: string): string | undefined => (/^data:image\/(png|jpeg|webp);base64,[A-Za-z0-9+/=]+$/.test(link) ? link : undefined)

class SvgWriter {
  readonly #fonts: FontBook
  readonly #picture: PictureAsLink
  readonly #defs: string[] = []
  readonly #glyphs = new Map<string, string>()
  readonly #links = new Map<string, string>()
  constructor(fonts: FontBook, picture: PictureAsLink) { this.#fonts = fonts; this.#picture = picture }
  get defs(): string { return this.#defs.length === 0 ? '' : `<defs>${this.#defs.join('')}</defs>` }
  #define(make: (id: string) => string): string {
    const id = this.#defs.length.toString(36)
    this.#defs.push(make(id))
    return id
  }
  readonly draw = (instructions: readonly Instruction[], alpha: number): string => instructions.map((i) => this.#one(i, alpha)).join('')
  #one(i: Instruction, alpha: number): string {
    switch (i.kind) {
      case 'link': return ''
      case 'glyphs': return this.#run(i, alpha)
      case 'path': return `<path d="${marks(i.path)}"${i.evenOdd === true ? ' fill-rule="evenodd"' : ''}${this.#fill(i.fill, alpha)}${this.#stroke(i.stroke, alpha)}/>`
      case 'picture': return this.#shown(i, alpha)
      case 'clip': {
        const id = this.#define((name) => `<clipPath id="${name}"><path d="${marks(i.path)}"${i.evenOdd === true ? ' clip-rule="evenodd"' : ''}/></clipPath>`)
        return `<g clip-path="url(#${id})">${this.draw(i.inside, alpha)}</g>`
      }
      case 'group': return `<g transform="matrix(${i.matrix.map((n) => String(Math.round(n * 1e5) / 1e5)).join(' ')})">${this.draw(i.inside, alpha * (i.opacity ?? 1))}</g>`
    }
  }
  #run({ font, size, colour: ink, opacity = 1, glyphs }: Of<'glyphs'>, alpha: number): string {
    const face = this.#fonts.face(font), scale = size / face.unitsPerEm, [first] = glyphs
    if (first === undefined || scale <= 0) return ''
    const name = `${font.family}${font.bold ? ' b' : ''}${font.italic ? ' i' : ''}`, seats = glyphs.map(({ id, x, y }) => {
      const key = `${name} ${id}`, outline = this.#glyphs.has(key) ? '' : face.outline(id), known = this.#glyphs.get(key) ?? (outline === '' ? '' : this.#define((own) => `<path id="${own}" d="${marks(outline)}"/>`)), up = Math.round((first.y - y) / scale)
      this.#glyphs.set(key, known)
      return known === '' ? '' : `<use href="#${known}" x="${Math.round((x - first.x) / scale)}"${up === 0 ? '' : ` y="${up}"`}/>`
    }).join('')
    return seats === '' ? '' : `<g fill="${colour(ink)}"${faded('fill-opacity', alpha * opacity)} transform="translate(${short(first.x)} ${short(first.y)}) scale(${scale.toFixed(6)} ${(-scale).toFixed(6)})">${seats}</g>`
  }
  #shown(picture: Of<'picture'>, alpha: number): string {
    const key = JSON.stringify([picture.media, picture.crop, picture.recolour, picture.tile, picture.frame.width, picture.frame.height]), link = inPicture(this.#links.get(key) ?? this.#picture(picture) ?? ''), { x, y, width, height } = picture.frame
    if (link === undefined) return ''
    this.#links.set(key, link)
    return `<image x="${short(x)}" y="${short(y)}" width="${short(width)}" height="${short(height)}" preserveAspectRatio="none"${faded('opacity', alpha * (picture.opacity ?? 1))} href="${link}"/>`
  }
  #fill(paint: Paint | undefined, alpha: number): string {
    if (paint === undefined) return ' fill="none"'
    if (paint.kind === 'solid') return `${colour(paint.colour) === '#000000' ? '' : ` fill="${colour(paint.colour)}"`}${faded('fill-opacity', alpha * (paint.opacity ?? 1))}`
    const stops = paint.stops.map((s) => `<stop offset="${short(Math.min(1, Math.max(0, s.at)))}" stop-color="${colour(s.colour)}"${faded('stop-opacity', s.opacity ?? 1)}/>`).join('')
    const id = this.#define((name) => (paint.kind === 'linear'
      ? `<linearGradient id="${name}" gradientUnits="userSpaceOnUse" x1="${short(paint.from[0])}" y1="${short(paint.from[1])}" x2="${short(paint.to[0])}" y2="${short(paint.to[1])}">${stops}</linearGradient>`
      : `<radialGradient id="${name}" gradientUnits="userSpaceOnUse" cx="${short(paint.centre[0])}" cy="${short(paint.centre[1])}" r="${short(paint.radius)}">${stops}</radialGradient>`))
    return ` fill="url(#${id})"${faded('fill-opacity', alpha)}`
  }
  #stroke(stroke: Stroke | undefined, alpha: number): string {
    if (stroke === undefined) return ''
    const { colour: ink, width, dash = [], cap = 'butt', join = 'miter', opacity = 1 } = stroke
    return ` stroke="${colour(ink)}" stroke-width="${short(width)}"${cap === 'butt' ? '' : ` stroke-linecap="${cap}"`}${join === 'miter' ? '' : ` stroke-linejoin="${join}"`}${dash.length === 0 ? '' : ` stroke-dasharray="${dash.map(short).join(' ')}"`}${faded('stroke-opacity', alpha * opacity)}`
  }
}
export function pageAsSvg({ width, height, instructions }: PageDrawing, fonts: FontBook, picture: PictureAsLink): string {
  const writer = new SvgWriter(fonts, picture), inside = writer.draw(instructions, 1), size = `${short(width)} ${short(height)}`
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${short(width)}" height="${short(height)}" viewBox="0 0 ${size}">${writer.defs}<rect width="${short(width)}" height="${short(height)}" fill="#FFFFFF"/>${inside}</svg>`
}
