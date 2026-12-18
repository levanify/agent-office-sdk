import { child, element, elementsOf, everyElement, mapElements, textOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import { emu, spill } from './picture-drawing.ts'
import type { Box } from './picture-tree.ts'
import { drop, emuPerPoint, firstElement, wholeOf } from './tree.ts'

export interface Turn { readonly rotation: number; readonly flipH: boolean; readonly flipV: boolean }
export interface DrawingSeat { readonly floats: boolean; readonly canvas: boolean; readonly turns: boolean; readonly locked: { readonly size: boolean; readonly place: boolean; readonly turn: boolean } }
const look: ReadonlyMap<string, readonly string[]> = new Map([['pic:pic', ['pic:spPr']], ['wps:wsp', ['wps:spPr']], ['wpg:wgp', ['wpg:grpSpPr']]])
const insideOf = (drawing: Element): Element | undefined => { const data = firstElement(drawing, 'a:graphicData'); return data === undefined ? undefined : elementsOf(data)[0] }
const lookOf = (drawing: Element): Element | undefined => { const inside = insideOf(drawing); return child(inside, look.get(inside?.name ?? '')?.[0] ?? '') }
const locks = ['a:graphicFrameLocks', 'a:picLocks', 'a:spLocks', 'a:grpSpLocks'] as const, yes = (value: string | undefined): boolean => value === '1' || value === 'true'

export function drawingSeat(drawing: Element): DrawingSeat {
  const inside = insideOf(drawing), frame = elementsOf(drawing)[0], found = locks.flatMap((name) => [...(frame === undefined ? [] : elementsOf(frame)), ...(inside === undefined ? [] : elementsOf(inside).flatMap((e) => [e, ...elementsOf(e)]))].flatMap((e) => child(e, name) ?? [])), has = (name: string): boolean => found.some((e) => yes(e.attributes[name]))
  return { floats: frame?.name === 'wp:anchor', canvas: inside?.name === 'wpc:wpc', turns: lookOf(drawing) !== undefined, locked: { size: has('noResize'), place: has('noMove'), turn: has('noRot') } }
}
export function turnedBy(drawing: Element, { rotation, flipH, flipV }: { readonly rotation?: number | undefined; readonly flipH?: boolean | undefined; readonly flipV?: boolean | undefined }): Turn {
  const now = child(lookOf(drawing), 'a:xfrm')?.attributes ?? {}, turn = rotation ?? (wholeOf(now['rot']) ?? 0) / 60_000
  return { rotation: ((turn % 360) + 360) % 360, flipH: flipH ?? yes(now['flipH']), flipV: flipV ?? yes(now['flipV']) }
}
const inFrame = (drawing: Element, change: (frame: Element) => Element): Element => withChildren(drawing, drawing.children.map((c) => (typeof c === 'string' ? c : change(c))))
const inLook = (drawing: Element, change: (xfrm: Element) => Element, missing: () => Element): Element => {
  const now = lookOf(drawing)
  if (now === undefined) return drawing
  const there = child(now, 'a:xfrm'), next = there === undefined ? withChildren(now, [missing(), ...now.children]) : withChildren(now, now.children.map((c) => (c === there ? change(there) : c)))
  return mapElements(drawing, (e) => (e === now ? next : e))
}
const bare = ({ width, height }: Box): Element => element('a:xfrm', {}, [element('a:off', { x: 0, y: 0 }), element('a:ext', { cx: emu(width), cy: emu(height) })])
const spilling = (drawing: Element, { width, height }: Box, turned: number): Element => inFrame(drawing, (frame) => withChildren(frame, frame.children.map((c) => (typeof c !== 'string' && c.name === 'wp:effectExtent' ? withAttributes(c, spill(width, height, turned)) : c))))
export function withSize(drawing: Element, box: Box, turned: number): Element {
  const size = { cx: emu(box.width), cy: emu(box.height) }, sized = inFrame(drawing, (frame) => { const free = drop(frame, 'wp14:sizeRelH', 'wp14:sizeRelV'); return withChildren(free, free.children.map((c) => (typeof c !== 'string' && c.name === 'wp:extent' ? withAttributes(c, size) : c))) })
  return spilling(inLook(sized, (xfrm) => withChildren(xfrm, xfrm.children.map((c) => (typeof c !== 'string' && c.name === 'a:ext' ? withAttributes(c, size) : c))), () => bare(box)), box, turned)
}
export function withTurn(drawing: Element, box: Box, { rotation, flipH, flipV }: Turn): Element {
  const turn = { rot: rotation === 0 ? undefined : Math.round(rotation * 60_000), flipH: flipH ? '1' : undefined, flipV: flipV ? '1' : undefined }
  return spilling(inLook(drawing, (xfrm) => withAttributes(xfrm, turn), () => withAttributes(bare(box), turn)), box, rotation)
}
interface Place { readonly x?: number | undefined; readonly y?: number | undefined; readonly moveX?: number | undefined; readonly moveY?: number | undefined }
export function withPlace(drawing: Element, { x, y, moveX, moveY }: Place): Element | undefined {
  const frame = elementsOf(drawing)[0], out = new Map<Element, Element>()
  for (const [name, at, by] of [['wp:positionH', x, moveX], ['wp:positionV', y, moveY]] as const) {
    if (at === undefined && by === undefined) continue
    const own = child(frame, name), offset = child(own, 'wp:posOffset'), now = offset === undefined ? undefined : (wholeOf(textOf(offset)) ?? 0) / emuPerPoint, from = at ?? now
    const wrapped = frame === undefined ? undefined : elementsOf(frame).find((e) => e === own || (e.name === 'mc:AlternateContent' && [...everyElement(e)].some((c) => c.name === name)))
    if (from === undefined || wrapped === undefined) return undefined
    out.set(wrapped, element(name, { relativeFrom: at !== undefined ? 'page' : own?.attributes['relativeFrom'] ?? 'page' }, [element('wp:posOffset', {}, [String(emu(from + (by ?? 0)))])]))
  }
  return inFrame(drawing, (anchor) => withChildren(withAttributes(anchor, { simplePos: '0' }), anchor.children.map((c) => (typeof c === 'string' ? c : out.get(c) ?? c))))
}
export const withoutOldCopy = (p: Element, number: string): Element => mapElements(p, (e) => (e.name === 'mc:AlternateContent' && elementsOf(e).some((c) => c.name === 'mc:Choice' && child(c, 'w:drawing') !== undefined && [...everyElement(c)].find((x) => x.name === 'wp:docPr')?.attributes['id'] === number) ? drop(e, 'mc:Fallback') : e))
