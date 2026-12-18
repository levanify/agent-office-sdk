import { child, elementsOf, withChildren, type Element } from '@office/ooxml'
import { contentOf, wrappers } from './inline.ts'
import { sameTree } from './tree.ts'

const deleted: ReadonlySet<string> = new Set(['w:del', 'w:moveFrom'])
const fieldParts: ReadonlySet<string> = new Set(['w:fldChar', 'w:instrText', 'w:delInstrText'])
export interface Reading { readonly at: number; readonly fields: number }
const fresh: Readonly<Reading> = { at: 0, fields: 1 }
const inCode = (fields: number): boolean => { for (let left = fields; left > 1; left >>= 1) if (left % 2 === 1) return true; return false }
const afterField = (fields: number, node: Element): number => {
  const kind = node.name === 'w:fldChar' ? node.attributes['w:fldCharType'] : undefined
  return kind === 'begin' ? fields * 2 + 1 : kind === 'separate' && fields > 1 ? fields & ~1 : kind === 'end' ? Math.max(1, fields >> 1) : fields
}
const lengthOf = (node: Element, fields: number): number => (fieldParts.has(node.name) || node.name === 'w:delText' || inCode(fields) ? 0 : contentOf(node)?.[1].length ?? 0)
function past(run: Element, start: Reading): Reading {
  let { at, fields } = start
  for (const node of elementsOf(run)) { fields = afterField(fields, node); at += lengthOf(node, fields) }
  return { at, fields }
}
export interface NodeAt { readonly node: Element; readonly at: number; readonly fields: number }
export function nodesAt(p: Element): readonly NodeAt[] {
  const out: NodeAt[] = []
  changeRuns(p, (run, from, _to, fields) => {
    let at = from, open = fields
    for (const node of run.name === 'w:r' ? elementsOf(run) : []) { out.push({ node, at, fields: open }); open = afterField(open, node); at += lengthOf(node, open) }
    return [run]
  })
  return out
}
export type RunChange = (run: Element, from: number, to: number, fields: number) => readonly Element[]
export interface Walked { readonly element: Element; readonly end: Reading }
export function changeRuns(parent: Element, change: RunChange, start: Reading = fresh): Walked {
  let here = start
  const children = parent.children.flatMap((c): readonly (Element | string)[] => {
    if (typeof c === 'string') return [c]
    const from = here
    if (c.name === 'w:r') { here = past(c, from); return change(c, from.at, here.at, from.fields) }
    if (isMaths(c)) { here = { ...from, at: from.at + 1 }; return change(c, from.at, here.at, from.fields) }
    if (!wrappers.has(c.name) || deleted.has(c.name)) return [c]
    const inside = changeRuns(c, change, from)
    here = inside.end
    return [inside.element]
  })
  return { element: children.length === parent.children.length && children.every((c, i) => c === parent.children[i]) ? parent : withChildren(parent, children), end: here }
}
const isMaths = (c: Element): boolean => c.name === 'm:oMath' || c.name === 'm:oMathPara'

const spaced = (text: string): Readonly<Record<string, string>> => (/^\s|\s$|\s\s/.test(text) ? { 'xml:space': 'preserve' } : {})
export const textNode = (text: string, name = 'w:t'): Element => ({ name, attributes: spaced(text), children: [text] })
export function splitRun(run: Element, offset: number, fields: number): readonly Element[] {
  if (offset <= 0 || run.name !== 'w:r') return [run]
  const properties = elementsOf(run).filter((c) => c.name === 'w:rPr'), first: Element[] = [], second: Element[] = []
  let at = 0, open = fields
  for (const node of elementsOf(run)) {
    if (node.name === 'w:rPr') continue
    open = afterField(open, node)
    const length = lengthOf(node, open)
    if (at >= offset) second.push(node)
    else if (at + length <= offset) first.push(node)
    else if (node.name !== 'w:t') { second.push(node); at = offset }
    else { const text = contentOf(node)?.[1] ?? ''; first.push(textNode(text.slice(0, offset - at))); second.push(textNode(text.slice(offset - at))) }
    at += length
  }
  return second.length === 0 || first.length === 0 ? [run] : [withChildren(run, [...properties, ...first]), withChildren(run, [...properties, ...second])]
}
export const splitAt = (p: Element, offset: number): Element => changeRuns(p, (run, from, to, fields) => (offset > from && offset < to ? splitRun(run, offset - from, fields) : [run])).element

const plainRun = (e: Element): boolean => e.name === 'w:r' && elementsOf(e).every((c) => c.name === 'w:rPr' || c.name === 'w:t' || c.name === 'w:tab' || c.name === 'w:br')
export function joinedRuns(parent: Element): Element {
  const out: (Element | string)[] = []
  let changed = false
  for (const c of parent.children) {
    const next = typeof c !== 'string' && wrappers.has(c.name) && !deleted.has(c.name) ? joinedRuns(c) : c, last = out.at(-1)
    if (next !== c) changed = true
    if (typeof next === 'string' || typeof last === 'string' || last === undefined || !plainRun(next) || !plainRun(last) || !sameTree(child(last, 'w:rPr'), child(next, 'w:rPr')) && (child(last, 'w:rPr') ?? child(next, 'w:rPr')) !== undefined) { out.push(next); continue }
    changed = true
    const before = [...last.children], after = elementsOf(next).filter((x) => x.name !== 'w:rPr'), end = before.at(-1), [start] = after
    if (end !== undefined && typeof end !== 'string' && end.name === 'w:t' && start?.name === 'w:t') { before.splice(-1, 1, textNode((contentOf(end)?.[1] ?? '') + (contentOf(start)?.[1] ?? ''))); after.shift() }
    out.splice(-1, 1, withChildren(last, [...before, ...after]))
  }
  return changed ? withChildren(parent, out) : parent
}

interface Seating { readonly element: Element; readonly end: Reading; readonly done: boolean }
function seat(parent: Element, offset: number, nodes: readonly Element[], start: Reading, inFields: boolean): Seating {
  const children: (Element | string)[] = []
  let here = start, done = false
  const fits = (): boolean => !done && here.at === offset && !inCode(here.fields) && (inFields || here.fields === 1)
  for (const c of parent.children) {
    const counts = typeof c !== 'string' && (c.name === 'w:r' || isMaths(c) || (wrappers.has(c.name) && !deleted.has(c.name)))
    if (typeof c === 'string' || !counts) { children.push(c); continue }
    if (fits()) { children.push(...nodes); done = true }
    const end = changeRuns({ name: 'x', attributes: {}, children: [c] }, (r) => [r], here).end
    if (!done && c.name !== 'w:r' && here.at < offset && offset < end.at) { const inside = seat(c, offset, nodes, here, inFields); children.push(inside.element); done = inside.done }
    else children.push(c)
    here = end
    if (fits()) { children.push(...nodes); done = true }
  }
  return { element: withChildren(parent, children), end: here, done }
}
export function insertAt(p: Element, offset: number, nodes: readonly Element[]): Element {
  const split = splitAt(p, offset), outside = seat(split, offset, nodes, fresh, false)
  if (outside.done) return outside.element
  const inside = seat(split, offset, nodes, fresh, true)
  return inside.done ? inside.element : withChildren(split, [...split.children, ...nodes])
}
