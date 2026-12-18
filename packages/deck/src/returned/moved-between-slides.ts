import { isElement, withAttributes, type Element } from '@office/ooxml'
import { timingChange } from '../model/grouping.ts'
import type { ShapeId, SlideId } from '../model/ids.ts'
import { keptXml } from '../model/parts.ts'
import { isShape, numberOfShape, seated, topOf } from '../model/shape-tree.ts'
import type { SlideEntry } from '../model/slides.ts'
import { movedAlong } from './following-marks.ts'
import type { PairedSlide } from './paired-slides.ts'
import type { SeenSlide } from './seen-slide.ts'
import type { Upload } from './taken-shape.ts'
import { pointingIn } from './taking-over.ts'

export interface Moved { readonly from: PairedSlide; readonly fromSlide: SlideId; readonly id: ShapeId; readonly to: PairedSlide; readonly seen: ShapeId }
export function movedBetween(pairs: readonly { readonly id: SlideId; readonly pair: PairedSlide }[]): readonly Moved[] {
  const key = (s: SeenSlide['shapes'][number]): string | undefined => (s.view.seat.group !== undefined || s.listed.text === '' ? undefined : `${s.listed.kind} ${s.listed.text}`)
  const left = pairs.flatMap(({ id, pair }) => pair.shapes.flatMap((s) => { const k = s.came === undefined ? key(s.gave) : undefined; return k === undefined ? [] : [{ k, id: s.id, from: pair, fromSlide: id }] }))
  const arrived = pairs.flatMap(({ pair }) => { const known = new Set(pair.shapes.map((s) => s.came)); return pair.came.shapes.flatMap((s) => { const k = known.has(s.id) ? undefined : key(s); return k === undefined ? [] : [{ k, seen: s.id, to: pair }] }) })
  const leftBy = Map.groupBy(left, (x) => x.k), arrivedBy = Map.groupBy(arrived, (x) => x.k)
  return [...leftBy].flatMap(([k, all]) => { const there = arrivedBy.get(k) ?? [], [one] = all, [other] = there; return one === undefined || other === undefined || all.length > 1 || there.length > 1 || one.from === other.to ? [] : [{ from: one.from, fromSlide: one.fromSlide, id: one.id, to: other.to, seen: other.seen }] })
}
const numbered = (shape: Element, number: string): Element => ({ ...shape, children: shape.children.map((c) => (!isElement(c) || isShape(c) ? c : c.name === 'p:cNvPr' ? withAttributes(c, { id: number }) : numbered(c, number))) })
export function broughtOver({ taking }: Upload, { id, fromSlide, number }: Moved & { readonly number: string }, to: SlideEntry): void {
  const source = taking.work.slide(fromSlide), tree = source === undefined ? undefined : taking.work.tree(source.path), found = seated(tree, id), from = `${fromSlide}/${id}`, there = `${to.id}/${id}`
  if (tree === undefined || found === undefined) return
  const done = taking.put('addShape', [
    ...timingChange(fromSlide, tree, new Set([numberOfShape(found.element)])), { kind: 'removeShape', slide: fromSlide, shape: id },
    { kind: 'addShape', slide: to.id, group: undefined, after: topOf(taking.work.tree(to.path)), xml: keptXml(numbered(found.element, number)) }, ...movedAlong(taking.work, from, there),
  ], 'a shape that moved to another slide')
  if (done) taking.putMargin({ comments: pointingIn(taking.mine.margin).filter((p) => p.what === 'a comment' && (p.at === from || p.at.startsWith(`${from}/`))).map((p) => ({ id: p.id, at: `${there}${p.at.slice(from.length)}` })) })
}
