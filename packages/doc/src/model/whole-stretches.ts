import { child, elementsOf, textOf, withChildren, type Element } from '@office/ooxml'
import { fieldName, readInline, wrappers, type Piece } from './inline.ts'
import { changeRuns, nodesAt } from './inline-tree.ts'
import { valueOf } from './tree.ts'

export interface Reach { readonly from: number; readonly to: number }
interface FieldThere extends Reach { readonly nodes: readonly Element[]; readonly code: string }
export function fieldsIn(p: Element): readonly FieldThere[] {
  const out: FieldThere[] = []
  let open: readonly FieldThere[] = []
  for (const { node, at } of nodesAt(p)) {
    const kind = node.name === 'w:fldChar' ? node.attributes['w:fldCharType'] : undefined, last = open.at(-1)
    if (kind === 'begin') open = [...open, { nodes: [node], code: '', from: at, to: at }]
    else if (last !== undefined && kind === 'end') { open = open.slice(0, -1); out.push({ ...last, nodes: [...last.nodes, node], to: at }) }
    else if (last !== undefined && (kind === 'separate' || node.name === 'w:instrText')) open = [...open.slice(0, -1), { ...last, nodes: [...last.nodes, node], code: last.code + (node.name === 'w:instrText' ? textOf(node) : '') }]
  }
  return out
}
export const withoutNodes = (p: Element, gone: ReadonlySet<Element>, left: (run: Element) => Element = (run) => run): Element => (gone.size === 0 ? p : changeRuns(p, (run) => {
  const stays = elementsOf(run).filter((n) => !gone.has(n))
  return stays.length === run.children.length ? [run] : stays.every((n) => n.name === 'w:rPr') ? [] : [left(withChildren(run, stays))]
}).element)

const worked: ReadonlySet<string> = new Set(['PAGE', 'NUMPAGES', 'SECTIONPAGES', 'SECTION', 'PAGEREF', 'SEQ', 'REF', 'NOTEREF'])
const isWorkedOut = (code: string): boolean => worked.has(fieldName(code))
const isLinked = (control: Element): boolean => valueOf(child(control, 'w:sdtPr'), 'w:tag')?.startsWith('office:l_') === true
const ownersOf = ({ control, field }: Piece): readonly Element[] => [...(control !== undefined && isLinked(control) ? [control] : []), ...(field?.simple === true ? [field.start] : [])]
function wrapped(p: Element): ReadonlyMap<Element, Reach> {
  const out = new Map<Element, Reach>()
  for (const piece of readInline(p).pieces) for (const owner of ownersOf(piece)) out.set(owner, { from: out.get(owner)?.from ?? piece.from, to: piece.to })
  return out
}
const reaches = (s: Reach, from: number, to: number): boolean => (from < to ? s.from < to && s.to > from : s.from < from && from < s.to)

export function wholeStretch(p: Element, { from, to }: Reach): Reach {
  const all = [...[...wrapped(p)].flatMap(([e, reach]) => (e.name === 'w:sdt' || isWorkedOut(e.attributes['w:instr'] ?? '') ? [reach] : [])), ...fieldsIn(p).filter((f) => isWorkedOut(f.code))].filter((s) => reaches(s, from, to))
  const end = Math.max(to, ...all.map((s) => s.to))
  return { from: from === to ? end : Math.min(from, ...all.map((s) => s.from)), to: end }
}
export function opened(p: Element, from: number, to: number): Element {
  const going = new Set([...wrapped(p)].flatMap(([e, reach]) => (reaches(reach, from, to) && (e.name === 'w:sdt' || isWorkedOut(e.attributes['w:instr'] ?? '') || (from <= reach.from && to >= reach.to)) ? [e] : [])))
  return unwrapped(withoutNodes(p, new Set(fieldsIn(p).filter((f) => isWorkedOut(f.code) && reaches(f, from, to)).flatMap((f) => f.nodes))), going)
}
function unwrapped(parent: Element, going: ReadonlySet<Element>): Element {
  if (going.size === 0) return parent
  const children = parent.children.flatMap((c): readonly (Element | string)[] => (typeof c === 'string' || !wrappers.has(c.name) ? [c] : going.has(c) ? unwrapped(child(c, 'w:sdtContent') ?? c, going).children : [unwrapped(c, going)]))
  return children.length === parent.children.length && children.every((c, i) => c === parent.children[i]) ? parent : withChildren(parent, children)
}
