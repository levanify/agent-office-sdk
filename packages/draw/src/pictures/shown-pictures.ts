import type { Cut, PictureCutter } from '@office/core'
import { at, child, isElement, shareIn, withAttributes, withChildren, type Element, type Node } from '@office/ooxml'
import { isHiddenObject } from '../model/hidden-object.ts'
import { pictureKind, typeOfKind } from './picture-kind.ts'
import { unpackedPicture } from './unpacked-picture.ts'
import { withoutMetadata } from './without-metadata.ts'

export type { Cut, PictureCutter }
export interface PicturePart {
  readonly bytes: Uint8Array
  readonly type: string
}
interface Placed {
  readonly path: string
  readonly rest: Cut
}
interface Ready extends Placed {
  readonly part: PicturePart
  readonly uncut: boolean
}
const whole: Readonly<Cut> = { left: 0, top: 0, right: 0, bottom: 0 },
  sides = ['left', 'top', 'right', 'bottom'] as const
const nothing = (): Uint8Array =>
  Uint8Array.from([
    137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 31, 21, 196,
    137, 0, 0, 0, 11, 73, 68, 65, 84, 120, 156, 99, 96, 0, 2, 0, 0, 5, 0, 1, 122, 94, 171, 63, 0, 0, 0, 0, 73, 69, 78,
    68, 174, 66, 96, 130,
  ])
export const isEmptyPicture = (bytes: Uint8Array): boolean => {
  const empty = nothing()
  return bytes.length === empty.length && empty.every((byte, i) => byte === bytes[i])
}

const fileLike =
  /^[^\\/]*[\\/].*\.\w{2,5}$|^[A-Za-z]:\\|^\\\\|^file:|\.(?:png|jpe?g|gif|bmp|tiff?|webp|svg|[ew]mf|heic|pdf|psd)$/i
type Sides = Readonly<Record<(typeof sides)[number], string>>
type PartIn = (said: string) => number | undefined
const officeSides: Sides = { left: 'l', top: 't', right: 'r', bottom: 'b' } as const,
  oldSides: Sides = { left: 'cropleft', top: 'croptop', right: 'cropright', bottom: 'cropbottom' } as const
const oldPart: PartIn = (said) => {
  const [, digits, unit] = /^\s*(-?(?:\d+(?:\.\d*)?|\.\d+))\s*(f|%)?\s*$/.exec(said) ?? []
  return digits === undefined ? undefined : Number(digits) / (unit === 'f' ? 65_536 : unit === '%' ? 100 : 1)
}
function cutIn(e: Element | undefined, names: Sides, partIn: PartIn): Cut | undefined {
  const part = (side: (typeof sides)[number]): number | undefined => {
    const said = e?.attributes[names[side]]
    return said === undefined ? 0 : partIn(said)
  }
  const left = part('left'),
    top = part('top'),
    right = part('right'),
    bottom = part('bottom')
  return left === undefined || top === undefined || right === undefined || bottom === undefined
    ? undefined
    : { left, top, right, bottom }
}
function beyondShape(cut: Cut, spread: Cut): Cut | undefined {
  const across = 1 - spread.left - spread.right,
    down = 1 - spread.top - spread.bottom,
    wide = 1 - cut.left - cut.right,
    high = 1 - cut.top - cut.bottom
  if (across <= 0 || down <= 0 || wide <= 0 || high <= 0) return undefined
  const lost = (side: number, whole: number, part: number): number => (Math.max(0, -side) / whole) * part
  return {
    left: cut.left + lost(spread.left, across, wide),
    top: cut.top + lost(spread.top, down, high),
    right: cut.right + lost(spread.right, across, wide),
    bottom: cut.bottom + lost(spread.bottom, down, high),
  }
}
const isWhole = (cut: Cut): boolean => sides.every((s) => Math.abs(cut[s]) < 1e-5)
export const coveredOf = (cut: Cut): { readonly inside: Cut; readonly rest: Cut } => {
  const inside = {
      left: Math.max(0, cut.left),
      top: Math.max(0, cut.top),
      right: Math.max(0, cut.right),
      bottom: Math.max(0, cut.bottom),
    },
    across = Math.max(1e-6, 1 - inside.left - inside.right),
    down = Math.max(1e-6, 1 - inside.top - inside.bottom)
  return {
    inside,
    rest: {
      left: Math.min(0, cut.left) / across,
      top: Math.min(0, cut.top) / down,
      right: Math.min(0, cut.right) / across,
      bottom: Math.min(0, cut.bottom) / down,
    },
  }
}

const isNameOfObject = (name: string): boolean => name.endsWith(':cNvPr') || name === 'wp:docPr'
function named(e: Element): Element {
  const { name, descr, title } = e.attributes,
    changes = {
      ...(fileLike.test(name ?? '') ? { name: 'Picture' } : {}),
      ...(fileLike.test(descr ?? '') ? { descr: undefined } : {}),
      ...(fileLike.test(title ?? '') ? { title: undefined } : {}),
    }
  return Object.keys(changes).length === 0 ? e : withAttributes(e, changes)
}

function nameOf(bytes: Uint8Array): string {
  let one = 0x811c9dc5,
    two = bytes.length
  for (const byte of bytes) {
    one = Math.imul(one ^ byte, 0x01000193)
    two = Math.imul(two ^ byte, 0x5bd1e995) ^ (two >>> 15)
  }
  return `${(one >>> 0).toString(36)}x${(two >>> 0).toString(36)}`
}
function readyPart(folder: string, shown: Uint8Array, rest: Cut, uncut: boolean): Ready {
  const kind = pictureKind(shown) ?? 'png'
  return {
    path: `${folder}/picture-${nameOf(shown)}.${kind === 'jpeg' ? 'jpg' : kind}`,
    part: { bytes: shown, type: typeOfKind(kind) },
    rest: isWhole(rest) ? whole : rest,
    uncut,
  }
}
export class KnownPictures {
  readonly #known = new WeakMap<Uint8Array, Map<string, Ready>>()
  ready(folder: string, given: Uint8Array, cut: Cut | undefined, cutter: PictureCutter | undefined): Ready {
    const known = this.#known.get(given) ?? new Map<string, Ready>(),
      key = cut === undefined ? 'unknown' : sides.map((s) => cut[s]).join(),
      there = known.get(key)
    if (there !== undefined) return there
    const made = cut === undefined ? readyPart(folder, nothing(), whole, false) : this.#made(folder, given, cut, cutter)
    if (!made.uncut) {
      known.set(key, made)
      this.#known.set(given, known)
    }
    return made
  }
  #made(folder: string, given: Uint8Array, cut: Cut, cutter: PictureCutter | undefined): Ready {
    const { inside, rest } = coveredOf(cut),
      shown = isEmptyPicture(given)
        ? given
        : ((isWhole(inside) ? withoutMetadata(unpackedPicture(given) ?? given) : undefined) ?? cutter?.(given, inside))
    return readyPart(folder, shown ?? nothing(), rest, shown === undefined)
  }
}

export class ShownPictures {
  readonly #folder: string
  readonly #cut: PictureCutter | undefined
  readonly #known: KnownPictures
  readonly #made = new Map<string, PicturePart>()
  readonly #uncut = new Set<string>()
  constructor(folder: string, cut?: PictureCutter, known = new KnownPictures()) {
    this.#folder = folder
    this.#cut = cut
    this.#known = known
  }
  get uncut(): ReadonlySet<string> {
    return this.#uncut
  }
  get made(): ReadonlyMap<string, PicturePart> {
    return this.#made
  }

  of(bytes: Uint8Array): Placed {
    return this.#of(bytes, whole)
  }
  #of(bytes: Uint8Array, cut: Cut | undefined): Placed {
    const { path, part, rest, uncut } = this.#known.ready(this.#folder, bytes, cut, this.#cut)
    this.#made.set(path, part)
    if (uncut) this.#uncut.add(path)
    return { path, rest }
  }

  shown(tree: Element, read: (reference: string) => Uint8Array | undefined, refer: (path: string) => string): Element {
    const one = (e: Element): Element => {
      if (isNameOfObject(e.name)) return named(e)
      if (e.name === 'a:blip') return this.#blip(e, whole, read, refer).blip
      if (e.name === 'v:imagedata' || e.name === 'v:fill' || e.name === 'v:stroke') return this.#old(e, read, refer)
      const blip = child(e, 'a:blip'),
        source = child(e, 'a:srcRect'),
        fill = at(e, 'a:stretch', 'a:fillRect')
      if (blip === undefined || (source === undefined && fill === undefined))
        return e.name.startsWith('v:') && fileLike.test(e.attributes['alt'] ?? '')
          ? withAttributes(e, { alt: undefined })
          : e
      const said = cutIn(source, officeSides, shareIn),
        spread = cutIn(fill, officeSides, shareIn),
        spills = spread === undefined || sides.some((s) => spread[s] < 0),
        cut = said === undefined || spread === undefined ? undefined : spills ? beyondShape(said, spread) : said
      const made = this.#blip(blip, cut, read, refer),
        { rest } = made,
        part = (n: number): string | undefined => (n === 0 ? undefined : String(Math.round(n * 100_000)))
      const cutSource =
        source === undefined
          ? undefined
          : {
              ...source,
              attributes: withAttributes(
                { ...source, attributes: {} },
                { l: part(rest.left), t: part(rest.top), r: part(rest.right), b: part(rest.bottom) },
              ).attributes,
            }
      const within =
        fill === undefined || !spills
          ? fill
          : withAttributes(
              fill,
              spread === undefined
                ? { l: undefined, t: undefined, r: undefined, b: undefined }
                : Object.fromEntries(sides.filter((s) => spread[s] < 0).map((s) => [officeSides[s], undefined])),
            )
      return withChildren(
        e,
        e.children.map((c) =>
          c === blip
            ? made.blip
            : c === source && cutSource !== undefined
              ? cutSource
              : within !== undefined && within !== fill && isElement(c) && c.name === 'a:stretch'
                ? withChildren(
                    c,
                    c.children.map((d) => (d === fill ? within : d)),
                  )
                : c,
        ),
      )
    }
    const walk = (e: Element): Element => {
      const next = one(e),
        done = next !== e && (e.name === 'a:blip' || child(next, 'a:blip') !== undefined),
        children = next.children.flatMap((c): readonly Node[] =>
          !isElement(c) ? [c] : isHiddenObject(c) ? [] : done && c.name === 'a:blip' ? [c] : [walk(c)],
        )
      return children.length === next.children.length && children.every((c, i) => c === next.children[i])
        ? next
        : withChildren(next, children)
    }
    return walk(tree)
  }
  #blip(
    blip: Element,
    cut: Cut | undefined,
    read: (reference: string) => Uint8Array | undefined,
    refer: (path: string) => string,
  ): { readonly blip: Element; readonly rest: Cut } {
    const bytes = read(blip.attributes['r:embed'] ?? ''),
      placed = bytes === undefined ? undefined : this.#of(bytes, cut)
    return {
      blip: withChildren(
        withAttributes(blip, { 'r:embed': placed === undefined ? undefined : refer(placed.path), 'r:link': undefined }),
        blip.children.filter((c) => !isElement(c) || c.name !== 'a:extLst'),
      ),
      rest: placed?.rest ?? whole,
    }
  }
  #old(e: Element, read: (reference: string) => Uint8Array | undefined, refer: (path: string) => string): Element {
    const name = ['r:id', 'r:embed', 'o:relid', 'r:pict'].find((n) => e.attributes[n] !== undefined),
      bytes = name === undefined ? undefined : read(e.attributes[name] ?? ''),
      placed = bytes === undefined ? undefined : this.#of(bytes, cutIn(e, oldSides, oldPart)),
      part = (n: number): string | undefined => (n === 0 ? undefined : String(n))
    const { rest } = placed ?? { rest: whole }
    return withAttributes(e, {
      'r:href': undefined,
      'o:href': undefined,
      'o:title': undefined,
      src: undefined,
      ...(name === undefined ? {} : { [name]: placed === undefined ? undefined : refer(placed.path) }),
      cropleft: part(rest.left),
      croptop: part(rest.top),
      cropright: part(rest.right),
      cropbottom: part(rest.bottom),
    })
  }
}
export const nameForAll = (name: string): string => (fileLike.test(name) ? 'Picture' : name)
export const isNotForAll = (e: Element): boolean => isHiddenObject(e) || (isNameOfObject(e.name) && named(e) !== e)
export const showsPictureOrHides = (e: Element): boolean =>
  e.name === 'a:blip' || e.name === 'v:imagedata' || isNotForAll(e)
