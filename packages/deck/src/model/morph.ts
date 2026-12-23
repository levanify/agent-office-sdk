import { at, everyElement, flagAt, type Element } from '@office/ooxml'
import { shapeAddress } from './address.ts'
import type { DeckReader } from './deck.ts'
import { aboutShape } from './shape-tree.ts'
import { shapesOn, type ShapeView } from './shapes.ts'
import type { SlideEntry } from './slides.ts'
import { timingOf } from './transition.ts'

interface Pair {
  readonly origin: ShapeView
  readonly match: 'id' | 'name'
}
export type MorphTarget =
  { readonly from: string; readonly match: 'id' | 'name' } | { readonly from: null; readonly match: 'fade' }
function identity(shape: ShapeView): string {
  const about = aboutShape(shape.element)
  const guid =
    about === undefined
      ? undefined
      : [...everyElement(about)].find((e) => e.name === 'a16:creationId')?.attributes['id']
  return guid !== undefined && /^\{[0-9a-f-]{36}\}$/i.test(guid) ? guid.toLowerCase() : shape.id
}
function distinct(
  shapes: readonly ShapeView[],
  key: (s: ShapeView) => string,
): ReadonlyMap<string, ShapeView | undefined> {
  const map = new Map<string, ShapeView | undefined>()
  for (const shape of shapes) {
    const value = key(shape)
    if (value.trim() !== '') map.set(value, map.has(value) ? undefined : shape)
  }
  return map
}
function geometry(shape: ShapeView): string | undefined {
  if (shape.kind === 'picture') return shape.kind
  if (shape.kind !== 'text' && shape.kind !== 'shape' && shape.kind !== 'line') return undefined
  const preset = at(shape.shown, 'p:spPr', 'a:prstGeom')?.attributes['prst']
  return preset === undefined ? undefined : shape.kind + '/' + preset
}
const visible = (s: ShapeView) => ![s.element, ...s.groups].some((e) => flagAt(aboutShape(e), 'hidden') === true)
export const morphable = (shape: ShapeView) => visible(shape) && geometry(shape) !== undefined
export function compatiblePair(origin: ShapeView, target: ShapeView): boolean {
  const kind = geometry(target)
  return kind !== undefined && kind === geometry(origin) && visible(origin) && visible(target)
}
export function morphPairs(from: Element | undefined, to: Element | undefined): ReadonlyMap<string, Pair> {
  const previous = shapesOn(from).filter(visible),
    current = shapesOn(to).filter(visible)
  const matched = new Map<string, Pair>(),
    used = new Set<string>()
  for (const method of ['directed', 'id', 'name'] as const) {
    const match = method === 'id' ? 'id' : 'name'
    const key =
      method === 'id' ? identity : (s: ShapeView) => (s.name.startsWith('!!') === (method === 'directed') ? s.name : '')
    const first = distinct(previous, key),
      last = distinct(current, key)
    for (const [value, shape] of last) {
      const origin = first.get(value)
      if (shape === undefined || origin === undefined || matched.has(shape.id) || used.has(origin.id)) continue
      if (!compatiblePair(origin, shape)) continue
      matched.set(shape.id, { origin, match })
      used.add(origin.id)
    }
  }
  return matched
}
export function morphInfo(deck: DeckReader, slide: SlideEntry, shape: ShapeView): { readonly morph?: MorphTarget } {
  const tree = deck.tree(slide.path)
  if (timingOf(tree).transition !== 'morph') return {}
  const before = deck.slides[deck.slides.findIndex((s) => s.id === slide.id) - 1]
  if (before !== undefined) {
    const pair = morphPairs(deck.tree(before.path), tree).get(shape.id)
    if (pair !== undefined) return { morph: { from: shapeAddress(deck, before, pair.origin), match: pair.match } }
  }
  return { morph: { from: null, match: 'fade' } }
}
