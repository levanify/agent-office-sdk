import { child, elementsOf, everyElement, withChildren, type Element } from '@office/ooxml'
import { wrappers } from './inline.ts'
import { insertAt } from './inline-tree.ts'
import { wholeStretch } from './whole-stretches.ts'

const added: ReadonlySet<string> = new Set(['w:ins', 'w:moveTo']), removed: ReadonlySet<string> = new Set(['w:del', 'w:moveFrom'])
interface Group { readonly isNew: boolean; readonly nodes: readonly Element[] }
const holdsRun = (nodes: readonly Element[]): boolean => nodes.some((n) => [...everyElement(n)].some((e) => e.name === 'w:r' || e.name === 'm:oMath'))

function groupsIn(parent: Element, fresh: ReadonlySet<Element>): readonly Group[] {
  const out: Group[] = []
  const add = ({ isNew, nodes }: Group): void => { const last = out.at(-1); if (last?.isNew === isNew) out.splice(-1, 1, { isNew, nodes: [...last.nodes, ...nodes] }); else out.push({ isNew, nodes }) }
  for (const c of elementsOf(parent)) {
    const body = c.name === 'w:sdt' ? child(c, 'w:sdtContent') : undefined, inner = !wrappers.has(c.name) || removed.has(c.name) ? [] : groupsIn(body ?? c, fresh)
    if (fresh.has(c) || inner.every((g) => !g.isNew)) { add({ isNew: fresh.has(c), nodes: [c] }); continue }
    let wrapped = false
    for (const g of inner) {
      const bare = added.has(c.name) ? g.isNew : body !== undefined && (g.isNew || wrapped), around = body === undefined ? withChildren(c, g.nodes) : withChildren(c, c.children.map((x) => (x === body ? withChildren(body, g.nodes) : x)))
      add({ isNew: g.isNew, nodes: bare ? g.nodes : [around] })
      if (!bare) wrapped = true
    }
  }
  return out
}
export function outsideRevisions(parent: Element, fresh: ReadonlySet<Element>): Element {
  const children = parent.children.flatMap((c): readonly (Element | string)[] => {
    if (typeof c === 'string' || !wrappers.has(c.name) || removed.has(c.name) || fresh.has(c)) return [c]
    if (!added.has(c.name)) return [outsideRevisions(c, fresh)]
    const groups = groupsIn(c, fresh)
    return groups.some((g) => g.isNew) ? groups.flatMap((g) => (g.isNew || !holdsRun(g.nodes) ? g.nodes : [withChildren(c, g.nodes)])) : [c]
  })
  return children.length === parent.children.length && children.every((c, i) => c === parent.children[i]) ? parent : withChildren(parent, children)
}
export const putAt = (p: Element, offset: number, nodes: readonly Element[]): Element => outsideRevisions(insertAt(p, wholeStretch(p, { from: offset, to: offset }).to, nodes), new Set(nodes))
