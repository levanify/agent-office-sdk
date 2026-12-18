import type { Context } from '@office/core'
import { isElement, withAttributes, type Element } from '@office/ooxml'
import type { ShapeId } from '../model/ids.ts'
import { ownId } from '../model/names.ts'
import { everyShape, isShape, numberOfShape } from '../model/shape-tree.ts'
import { newShapeId } from '../model/targets.ts'
import { matchLists, type Matched } from './matched-lists.ts'
import type { Program } from './saving-program.ts'
import type { SeenShape, SeenSlide } from './seen-slide.ts'

export interface PairedShape { readonly id: ShapeId; readonly number: string; readonly gave: SeenShape; readonly came: ShapeId | undefined; readonly unsure: boolean; readonly from?: SeenSlide }
export interface PairedSlide {
  readonly mine: Element
  readonly gave: SeenSlide
  readonly came: SeenSlide
  readonly unsure: boolean
  readonly shapes: readonly PairedShape[]
  readonly twins: readonly (readonly ShapeId[])[]
}
function ourNames(mine: Element, gave: SeenSlide): ReadonlyMap<ShapeId, { readonly id: ShapeId; readonly number: string }> {
  const byNumber = Map.groupBy(everyShape(mine), (s) => numberOfShape(s.element)), times = new Map<string, number>(), found = new Map<ShapeId, { readonly id: ShapeId; readonly number: string }>()
  for (const s of gave.shapes) {
    const before = times.get(s.number) ?? 0, own = byNumber.get(s.number)?.[before]
    times.set(s.number, before + 1)
    if (own !== undefined) found.set(s.id, { id: own.id, number: s.number })
  }
  return found
}
export function pairedSlide(mine: Element, gave: SeenSlide, came: SeenSlide, unsure: boolean, program: Program): PairedSlide {
  const names = ourNames(mine, gave), matched: Matched = matchLists(gave.shapes.map((s) => s.listed), came.shapes.map((s) => s.listed), program.keepsItAll)
  const shapes = gave.shapes.flatMap((s, i): readonly PairedShape[] => { const own = names.get(s.id), j = matched.nowOf[i]; return own === undefined ? [] : [{ ...own, gave: s, came: j === undefined ? undefined : came.shapes[j]?.id, unsure: j !== undefined && matched.unsure.has(j) }] })
  const idOf = new Map(shapes.map((s) => [s.gave.id, s.id]))
  return { mine, gave, came, unsure, shapes, twins: matched.twins.map((group) => group.flatMap((i) => { const seen = gave.shapes[i], id = seen === undefined ? undefined : idOf.get(seen.id); return id === undefined ? [] : [id] })) }
}

export function withoutRedrawn(tree: Element, shapes: readonly ShapeId[]): Element {
  const gone = new Set<string>(shapes), walk = (e: Element): Element => ({ ...e, children: e.children.filter((c) => !isElement(c) || !gone.has(c.attributes[ownId] ?? '')).map((c) => (isElement(c) ? walk(c) : c)) })
  return gone.size === 0 ? tree : walk(tree)
}
export interface Named { readonly tree: Element; readonly idOf: ReadonlyMap<string, ShapeId> }
export function inOurNames(tree: Element, shapes: readonly { readonly id: ShapeId; readonly seen: ShapeId; readonly number: string }[], used: ReadonlySet<string>, context: Pick<Context, 'ids'>): Named {
  const known = new Map<string, { readonly id: ShapeId; readonly number: string }>(shapes.map((s) => [s.seen, s])), taken = new Set([...used, ...shapes.map((s) => s.number)]), numbers = new Map<string, string>(), idOf = new Map<string, ShapeId>(), numberFor = new Map<string, string>()
  let next = 1 + Math.max(1, ...[...taken].map(Number).filter(Number.isFinite))
  for (const { element, id } of everyShape(tree)) {
    const was = numberOfShape(element), own = known.get(id)
    let number = own?.number ?? was
    if (own === undefined) { if (taken.has(number) || number === '' || number === '1') number = String(next++); taken.add(number) }
    idOf.set(id, own?.id ?? newShapeId(context))
    numberFor.set(id, number)
    if (!numbers.has(was)) numbers.set(was, number)
  }
  const ends = (e: Element): Element => {
    const changes: Record<string, string> = {}, to = (name: string): void => { const before = e.attributes[name], after = before === undefined ? undefined : numbers.get(before); if (after !== undefined && after !== before) changes[name] = after }
    if (e.name === 'a:stCxn' || e.name === 'a:endCxn') to('id')
    to('spid')
    return Object.keys(changes).length === 0 ? e : withAttributes(e, changes)
  }
  const walk = (e: Element, number: string | undefined): Element => {
    const seen = isShape(e) ? e.attributes[ownId] : undefined, here = seen === undefined ? number : numberFor.get(seen), named = seen === undefined ? ends(e) : withAttributes(e, { [ownId]: idOf.get(seen) })
    const numbered = named.name === 'p:cNvPr' && here !== undefined && named.attributes['id'] !== here ? withAttributes(named, { id: here }) : named
    return numbered.children.length === 0 ? numbered : { ...numbered, children: numbered.children.map((c) => (isElement(c) ? walk(c, here) : c)) }
  }
  return { tree: walk(tree, undefined), idOf }
}
