import { elementsOf, withChildren, type Element, type Node } from '@office/ooxml'

const starts: ReadonlySet<string> = new Set(['w:moveFromRangeStart', 'w:moveToRangeStart']), ends: ReadonlySet<string> = new Set(['w:moveFromRangeEnd', 'w:moveToRangeEnd']), halves: ReadonlySet<string> = new Set(['w:moveFrom', 'w:moveTo'])
interface Open { readonly side: string; readonly id: string; readonly name: string }
const sideOf = (e: Element): string => e.name.slice(0, e.name.startsWith('w:moveFrom') ? 10 : 8), idOfRange = (e: Element): string => e.attributes['w:id'] ?? ''

export function namesOfMoves(container: Element): ReadonlyMap<Element, string> {
  const names = new Map<Element, string>()
  let open: readonly Open[] = []
  const walk = (parent: Element): void => {
    const own = new Map<string, string>(), children = elementsOf(parent)
    for (const c of children.filter((x) => x.name !== 'w:pPr')) {
      if (starts.has(c.name)) open = [...open, { side: sideOf(c), id: idOfRange(c), name: c.attributes['w:name'] ?? '' }]
      else if (ends.has(c.name)) open = open.filter((r) => r.side !== sideOf(c) || r.id !== idOfRange(c))
      for (const r of open) own.set(r.side, r.name)
      const name = halves.has(c.name) ? open.findLast((r) => r.side === c.name)?.name : undefined
      if (name !== undefined && name !== '') names.set(c, name)
      walk(c)
    }
    for (const mark of children.filter((x) => x.name === 'w:pPr').flatMap(elementsOf).filter((x) => x.name === 'w:rPr').flatMap(elementsOf)) { const name = halves.has(mark.name) ? own.get(mark.name) : undefined; if (name !== undefined && name !== '') names.set(mark, name) }
  }
  walk(container)
  return names
}
export function withoutMoves(children: readonly Node[], ended: ReadonlySet<string>): readonly Node[] {
  if (ended.size === 0) return children
  const gone = new Set<string>()
  const find = (nodes: readonly Node[]): void => { for (const c of nodes) if (typeof c !== 'string') { if (starts.has(c.name) && ended.has(c.attributes['w:name'] ?? '')) gone.add(`${sideOf(c)} ${idOfRange(c)}`); find(c.children) } }
  const left = (nodes: readonly Node[]): readonly Node[] => {
    const next = nodes.flatMap((c): readonly Node[] => {
      if (typeof c === 'string') return [c]
      if ((starts.has(c.name) || ends.has(c.name)) && gone.has(`${sideOf(c)} ${idOfRange(c)}`)) return []
      const inside = left(c.children)
      return [inside === c.children ? c : withChildren(c, inside)]
    })
    return next.length === nodes.length && next.every((c, i) => c === nodes[i]) ? nodes : next
  }
  find(children)
  return gone.size === 0 ? children : left(children)
}
