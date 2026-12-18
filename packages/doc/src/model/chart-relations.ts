import { mapElements, withAttributes, type Element, type Relation } from '@office/ooxml'

const said = ({ type, target, external }: Omit<Relation, 'id'>): string => `${external ? 'out' : 'in'}|${type}|${target}`
function read(value: string): Omit<Relation, 'id'> | undefined {
  const [way = '', type = '', ...target] = value.split('|')
  return (way === 'in' || way === 'out') && target.length > 0 ? { type, target: target.join('|'), external: way === 'out' } : undefined
}
const changed = (tree: Element, change: (value: string) => string): Element => mapElements(tree, (e) => {
  const next = Object.entries(e.attributes).flatMap(([name, value]) => { const after = name.startsWith('r:') ? change(value) : value; return after === value ? [] : [[name, after] as const] })
  return next.length === 0 ? e : withAttributes(e, Object.fromEntries(next))
})
export function withTargets(tree: Element, relations: readonly Relation[]): Element {
  const known = new Map(relations.map((r) => [r.id, said(r)]))
  return changed(tree, (id) => known.get(id) ?? id)
}
export const idsIn = (tree: Element): ReadonlySet<string> => { const ids = new Set<string>(); changed(tree, (id) => { ids.add(id); return id }); return ids }
export function withIds(tree: Element, relations: readonly Relation[], before: Element | undefined): { readonly tree: Element; readonly relations: readonly Relation[] } {
  const known = new Map(relations.map((r) => [said(r), r])), ids = new Set(relations.map((r) => r.id)), used = new Set<string>()
  let next = 1
  const named = changed(tree, (value) => {
    const to = read(value)
    if (to === undefined) { used.add(value); return value }
    let relation = known.get(value)
    if (relation === undefined) { while (ids.has(`rId${next}`)) next++; relation = { id: `rId${next}`, ...to }; ids.add(relation.id); known.set(value, relation) }
    used.add(relation.id)
    return relation.id
  })
  const was = before === undefined ? new Set<string>() : idsIn(before)
  return { tree: named, relations: [...known.values()].filter((r) => used.has(r.id) || !was.has(r.id)) }
}
