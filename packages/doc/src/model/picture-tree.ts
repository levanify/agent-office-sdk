import { isRefusal, refuse } from '@office/core'
import { child, element, elementsOf, everyElement, mapElements, shareAt, withAttributes, withChildren, type Element } from '@office/ooxml'
import { picturesIn } from './address.ts'
import type { DocReader } from './doc.ts'
import { emu, spill } from './picture-drawing.ts'
import { found, type FoundBlock, type Invalid } from './targets.ts'
import { drop, emuPerPoint, wholeOf } from './tree.ts'

export interface Box { readonly width: number; readonly height: number }
export interface Crop { readonly left: number; readonly top: number; readonly right: number; readonly bottom: number }
export const noCrop: Readonly<Crop> = { left: 0, top: 0, right: 0, bottom: 0 }
export interface PictureThere extends FoundBlock { readonly drawing: Element; readonly number: string; readonly picture: Element | undefined; readonly box: Box; readonly turned: number }

const within = (e: Element, name: string): Element | undefined => { for (const x of everyElement(e)) if (x.name === name) return x; return undefined }
export function drawingAt(doc: DocReader, address: string): PictureThere | Invalid {
  const at = found(doc, address)
  if (isRefusal(at)) return at
  const all = at.element.name === 'w:p' ? picturesIn(doc, at.element, at.id) : [], one = at.spot.drawing === undefined ? all.length === 1 ? all[0] : undefined : all.find((p) => p.number === at.spot.drawing)
  if (one === undefined) return refuse('invalid', all.length > 1 ? `${address} holds ${all.length} pictures. Name one, such as "picture 2"` : `There is no picture at ${address}`)
  const frame = elementsOf(one.drawing)[0], extent = child(frame, 'wp:extent'), data = within(one.drawing, 'a:graphicData'), picture = child(data, 'pic:pic')
  const size = { width: (wholeOf(extent?.attributes['cx']) ?? 0) / emuPerPoint, height: (wholeOf(extent?.attributes['cy']) ?? 0) / emuPerPoint }
  return { ...at, drawing: one.drawing, number: one.number, picture, box: size, turned: (wholeOf(child(child(picture, 'pic:spPr'), 'a:xfrm')?.attributes['rot']) ?? 0) / 60_000 }
}
export function cropOf(picture: Element): Crop | undefined {
  const cut = child(child(picture, 'pic:blipFill'), 'a:srcRect'), part = (name: string): number | undefined => (cut?.attributes[name] === undefined ? 0 : shareAt(cut, name)), left = part('l'), top = part('t'), right = part('r'), bottom = part('b')
  return left === undefined || top === undefined || right === undefined || bottom === undefined ? undefined : { left, top, right, bottom }
}
export function withCropped(drawing: Element, crop: Crop): Element {
  const bare = crop.left === 0 && crop.top === 0 && crop.right === 0 && crop.bottom === 0, share = (n: number): number | undefined => (n === 0 ? undefined : Math.round(n * 100_000))
  return mapElements(drawing, (e) => {
    if (e.name !== 'pic:blipFill') return e
    const rest = drop(e, 'a:srcRect'), after = rest.children.findIndex((c) => typeof c !== 'string' && c.name === 'a:blip') + 1
    return bare ? rest : withChildren(rest, [...rest.children.slice(0, after), element('a:srcRect', { l: share(crop.left), t: share(crop.top), r: share(crop.right), b: share(crop.bottom) }), ...rest.children.slice(after)])
  })
}
export function withBox(drawing: Element, { width, height }: Box, turned: number): Element {
  const size = { cx: emu(width), cy: emu(height) }
  return mapElements(drawing, (e) => {
    if (e.name === 'wp:extent') return withAttributes(e, size)
    if (e.name === 'wp:effectExtent') return withAttributes(e, spill(width, height, turned))
    if (e.name === 'pic:spPr') return withChildren(e, e.children.map((c) => (typeof c === 'string' || c.name !== 'a:xfrm' ? c : withChildren(c, c.children.map((x) => (typeof x === 'string' || x.name !== 'a:ext' ? x : withAttributes(x, size)))))))
    return e
  })
}
export const withPicture = (drawing: Element, relation: string, turned: number): Element => mapElements(drawing, (e) => {
  if (e.name === 'a:blip') return { ...e, attributes: { 'r:embed': relation }, children: e.children.filter((c) => typeof c !== 'string' && c.name !== 'a:extLst') }
  return e.name === 'a:xfrm' && e.attributes['rot'] !== (turned === 0 ? undefined : String(turned * 60_000)) ? withAttributes(e, { rot: turned === 0 ? undefined : turned * 60_000 }) : e
})
export const withDescription = (drawing: Element, text: string): Element => mapElements(drawing, (e) => (e.name === 'wp:docPr' || e.name === 'pic:cNvPr' ? withAttributes(e, { descr: text }) : e))
export const changedDrawing = (p: Element, number: string, change: (drawing: Element) => Element): Element => mapElements(p, (e) => (e.name === 'w:drawing' && within(e, 'wp:docPr')?.attributes['id'] === number ? change(e) : e))
