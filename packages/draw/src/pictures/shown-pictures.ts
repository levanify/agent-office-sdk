import { child, elementsOf, isElement, numberAt, withAttributes, withChildren, type Element, type Node } from '@office/ooxml'
import { pictureKind, typeOfKind } from './picture-kind.ts'
import { unpackedPicture } from './unpacked-picture.ts'
import { withoutMetadata } from './without-metadata.ts'

export interface Cut { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number }
export type PictureCutter = (bytes: Uint8Array, cut: Cut) => Uint8Array | undefined
export interface PicturePart { readonly bytes: Uint8Array; readonly type: string }
interface Placed { readonly path: string; readonly rest: Cut }
const whole: Readonly<Cut> = { left: 0, top: 0, right: 0, bottom: 0 }, sides = ['left', 'top', 'right', 'bottom'] as const
const nothing = (): Uint8Array => Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 31, 21, 196, 137, 0, 0, 0, 11, 73, 68, 65, 84, 120, 156, 99, 96, 0, 2, 0, 0, 5, 0, 1, 122, 94, 171, 63, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130])

const fileLike = /[\\/].*\.\w{2,5}$|^[A-Za-z]:\\|^\\\\|^file:|\.(?:png|jpe?g|gif|bmp|tiff?|webp|svg|[ew]mf|heic|pdf|psd)$/i
const officeCut = (e: Element | undefined): Cut => { const part = (name: string): number => (numberAt(e, name) ?? 0) / 100_000; return { left: part('l'), top: part('t'), right: part('r'), bottom: part('b') } }
const numberIn = (said: string | undefined): number => { const n = Number.parseFloat(said ?? '0'); return Number.isFinite(n) ? n : 0 }
const oldPart = (said: string | undefined): number => { const n = numberIn(said); return said?.endsWith('f') === true ? n / 65_536 : said?.endsWith('%') === true ? n / 100 : n }
const oldCut = (e: Element): Cut => ({ left: oldPart(e.attributes['cropleft']), top: oldPart(e.attributes['croptop']), right: oldPart(e.attributes['cropright']), bottom: oldPart(e.attributes['cropbottom']) })
const isWhole = (cut: Cut): boolean => sides.every((s) => Math.abs(cut[s]) < 1e-5)
export const coveredOf = (cut: Cut): { readonly inside: Cut; readonly rest: Cut } => {
  const inside = { left: Math.max(0, cut.left), top: Math.max(0, cut.top), right: Math.max(0, cut.right), bottom: Math.max(0, cut.bottom) }, across = Math.max(1e-6, 1 - inside.left - inside.right), down = Math.max(1e-6, 1 - inside.top - inside.bottom)
  return { inside, rest: { left: Math.min(0, cut.left) / across, top: Math.min(0, cut.top) / down, right: Math.min(0, cut.right) / across, bottom: Math.min(0, cut.bottom) / down } }
}

const isSaidHidden = (e: Element): boolean => e.attributes['hidden'] === '1' || e.attributes['hidden'] === 'true' || /visibility:\s*hidden/.test(e.attributes['style'] ?? '')
export function isHiddenObject(e: Element): boolean {
  if (/^v:(?:shape|rect|oval|line|group|roundrect|image|polyline|arc|curve)$/.test(e.name)) return isSaidHidden(e)
  if (e.name === 'w:drawing' || e.name === 'w:pict') return elementsOf(e).some((c) => isHiddenObject(c) || elementsOf(c).some((d) => d.name === 'wp:docPr' && isSaidHidden(d)))
  return elementsOf(e).some((c) => c.name.endsWith(':cNvPr') && isSaidHidden(c) || /:nv\w+Pr$/.test(c.name) && elementsOf(c).some((d) => d.name.endsWith(':cNvPr') && isSaidHidden(d)))
}
const isNameOfObject = (name: string): boolean => name.endsWith(':cNvPr') || name === 'wp:docPr'
function named(e: Element): Element {
  const { name, descr, title } = e.attributes, changes = { ...(fileLike.test(name ?? '') ? { name: 'Picture' } : {}), ...(fileLike.test(descr ?? '') ? { descr: undefined } : {}), ...(fileLike.test(title ?? '') ? { title: undefined } : {}) }
  return Object.keys(changes).length === 0 ? e : withAttributes(e, changes)
}

export class ShownPictures {
  readonly #folder: string
  readonly #cut: PictureCutter | undefined
  readonly #made = new Map<string, PicturePart>()
  readonly #known = new Map<Uint8Array, Map<string, Placed>>()
  constructor(folder: string, cut?: PictureCutter) { this.#folder = folder; this.#cut = cut }
  get made(): ReadonlyMap<string, PicturePart> { return this.#made }

  of(bytes: Uint8Array, cut: Cut = whole): Placed {
    const known = this.#known.get(bytes) ?? new Map<string, Placed>(), key = sides.map((s) => cut[s]).join(), there = known.get(key)
    this.#known.set(bytes, known)
    if (there !== undefined) return there
    const placed = this.#place(bytes, cut)
    known.set(key, placed)
    return placed
  }
  #place(given: Uint8Array, cut: Cut): Placed {
    const bytes = unpackedPicture(given) ?? given, { inside, rest } = coveredOf(cut), isCut = !isWhole(inside), ready = isCut ? undefined : withoutMetadata(bytes), shown = ready ?? this.#cut?.(given, inside) ?? nothing(), kind = pictureKind(shown) ?? 'png'
    const path = `${this.#folder}/picture${this.#made.size + 1}.${kind === 'jpeg' ? 'jpg' : kind}`
    this.#made.set(path, { bytes: shown, type: typeOfKind(kind) })
    return { path, rest: isWhole(rest) ? whole : rest }
  }

  shown(tree: Element, read: (reference: string) => Uint8Array | undefined, refer: (path: string) => string): Element {
    const one = (e: Element): Element => {
      if (isNameOfObject(e.name)) return named(e)
      if (e.name === 'a:blip') return this.#blip(e, whole, read, refer).blip
      if (e.name === 'v:imagedata' || e.name === 'v:fill') return this.#old(e, read, refer)
      const blip = child(e, 'a:blip'), source = child(e, 'a:srcRect')
      if (blip === undefined || source === undefined) return e.name.startsWith('v:') && fileLike.test(e.attributes['alt'] ?? '') ? withAttributes(e, { alt: undefined }) : e
      const made = this.#blip(blip, officeCut(source), read, refer), { rest } = made, part = (n: number): string | undefined => (n === 0 ? undefined : String(Math.round(n * 100_000)))
      return withChildren(e, e.children.map((c) => (c === blip ? made.blip : c === source ? { ...source, attributes: withAttributes({ ...source, attributes: {} }, { l: part(rest.left), t: part(rest.top), r: part(rest.right), b: part(rest.bottom) }).attributes } : c)))
    }
    const walk = (e: Element): Element => {
      const next = one(e), done = next !== e && (e.name === 'a:blip' || child(next, 'a:blip') !== undefined), children = next.children.flatMap((c): readonly Node[] => (!isElement(c) ? [c] : isHiddenObject(c) ? [] : done && c.name === 'a:blip' ? [c] : [walk(c)]))
      return children.length === next.children.length && children.every((c, i) => c === next.children[i]) ? next : withChildren(next, children)
    }
    return walk(tree)
  }
  #blip(blip: Element, cut: Cut, read: (reference: string) => Uint8Array | undefined, refer: (path: string) => string): { readonly blip: Element; readonly rest: Cut } {
    const bytes = read(blip.attributes['r:embed'] ?? ''), placed = bytes === undefined ? undefined : this.of(bytes, cut)
    return { blip: withChildren(withAttributes(blip, { 'r:embed': placed === undefined ? undefined : refer(placed.path), 'r:link': undefined }), blip.children.filter((c) => !isElement(c) || c.name !== 'a:extLst')), rest: placed?.rest ?? whole }
  }
  #old(e: Element, read: (reference: string) => Uint8Array | undefined, refer: (path: string) => string): Element {
    const name = ['r:id', 'r:embed', 'o:relid', 'r:pict'].find((n) => e.attributes[n] !== undefined), bytes = name === undefined ? undefined : read(e.attributes[name] ?? ''), placed = bytes === undefined ? undefined : this.of(bytes, oldCut(e)), part = (n: number): string | undefined => (n === 0 ? undefined : String(n))
    const { rest } = placed ?? { rest: whole }
    return withAttributes(e, { 'r:href': undefined, 'o:href': undefined, 'o:title': undefined, src: undefined, ...(name === undefined ? {} : { [name]: placed === undefined ? undefined : refer(placed.path) }), cropleft: part(rest.left), croptop: part(rest.top), cropright: part(rest.right), cropbottom: part(rest.bottom) })
  }
}
export const nameForAll = (name: string): string => (fileLike.test(name) ? 'Picture' : name)
export const isNotForAll = (e: Element): boolean => isHiddenObject(e) || (isNameOfObject(e.name) && named(e) !== e)
export const showsPictureOrHides = (e: Element): boolean => e.name === 'a:blip' || e.name === 'v:imagedata' || isNotForAll(e)
