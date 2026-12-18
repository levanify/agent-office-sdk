import { elementsOf, textOf, withChildren, type Element } from '@office/ooxml'
import { changeRuns, joinedRuns, nodesAt, splitAt } from './inline-tree.ts'
import { divided } from './text-changes.ts'
import { fieldName, readInline } from './inline.ts'
import { drop, valueOf, withProperties } from './tree.ts'

interface Open { readonly nodes: readonly Element[]; readonly code: string; readonly from: number }
function linkFields(p: Element, from: number, to: number): ReadonlySet<Element> {
  const gone = new Set<Element>()
  let open: readonly Open[] = []
  for (const { node, at } of nodesAt(p)) {
    const kind = node.name === 'w:fldChar' ? node.attributes['w:fldCharType'] : undefined, last = open.at(-1)
    if (kind === 'begin') open = [...open, { nodes: [node], code: '', from: at }]
    else if (last !== undefined && kind === 'end') { open = open.slice(0, -1); if (fieldName(last.code) === 'HYPERLINK' && last.from < to && at > from) for (const n of [...last.nodes, node]) gone.add(n) }
    else if (last !== undefined && (kind === 'separate' || node.name === 'w:instrText')) open = [...open.slice(0, -1), { ...last, nodes: [...last.nodes, node], code: last.code + (node.name === 'w:instrText' ? textOf(node) : '') }]
  }
  return gone
}
const bare = (run: Element, styles: ReadonlySet<string>): Element => withProperties(run, 'w:rPr', (look) => (styles.has(valueOf(look, 'w:rStyle') ?? '') ? drop(look, 'w:rStyle') : look))
const unlinked = (parent: Element, styles: ReadonlySet<string>): Element => withChildren(parent, parent.children.flatMap((c): readonly (Element | string)[] => {
  if (typeof c === 'string' || c.name === 'w:pPr') return [c]
  if (c.name === 'w:hyperlink') return unlinked(c, styles).children
  return c.name === 'w:r' ? [bare(c, styles)] : [unlinked(c, styles)]
}))
export function relinked(p: Element, from: number, to: number, styles: ReadonlySet<string>, wrap: (runs: readonly Element[]) => readonly Element[]): Element {
  const fields = linkFields(p, from, to), clean = fields.size === 0 ? p : changeRuns(p, (run) => { const left = elementsOf(run).filter((n) => !fields.has(n)); return left.length === run.children.length ? [run] : left.every((n) => n.name === 'w:rPr') ? [] : [bare(withChildren(run, left), styles)] }).element
  const [before, rest] = divided(splitAt(splitAt(clean, from), to), from), [middle, after] = divided({ name: 'w:p', attributes: {}, children: rest.children }, to - from)
  const inside = unlinked(middle, styles)
  return joinedRuns(withChildren(p, [...before.children, ...(readInline(inside).text === '' ? inside.children : wrap(elementsOf(inside))), ...after.children]))
}
