import { child, element, elementsOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import { contentOf, objectCharacter, wrappers } from './inline.ts'
import { changeRuns, nodesAt } from './inline-tree.ts'
import { runOf } from './text-changes.ts'

export interface FieldSeat { readonly code: string; readonly at: number; readonly start: Element; readonly results: readonly Element[]; readonly separated: boolean; readonly end: Element | undefined }
interface Open { readonly code: string; readonly at: number; readonly start: Element; readonly results: readonly Element[]; readonly separated: boolean }
const text = (node: Element): string => node.children.filter((c) => typeof c === 'string').join('')

export function fieldSeats(p: Element): readonly FieldSeat[] {
  const out: FieldSeat[] = []
  let open: readonly Open[] = []
  for (const { node, at } of nodesAt(p)) {
    const last = open.at(-1), kind = node.name === 'w:fldChar' ? node.attributes['w:fldCharType'] : undefined
    if (kind === 'begin') open = [...open, { code: '', at, start: node, results: [], separated: false }]
    else if (last === undefined) continue
    else if (kind === 'separate') open = [...open.slice(0, -1), { ...last, separated: true }]
    else if (kind === 'end') { open = open.slice(0, -1); out.push({ ...last, code: last.code.trim(), end: node }) }
    else if (node.name === 'w:instrText' && !last.separated) open = [...open.slice(0, -1), { ...last, code: last.code + text(node) }]
    else if (node.name !== 'w:rPr') open = open.map((f) => (f.separated ? { ...f, results: [...f.results, node] } : f))
  }
  let reading = { at: 0, fields: 1 }
  const simple = (parent: Element): void => {
    for (const c of elementsOf(parent)) {
      const { at } = reading
      if (c.name === 'w:fldSimple') out.push({ code: (c.attributes['w:instr'] ?? '').trim(), at, start: c, results: elementsOf(c), separated: true, end: undefined })
      if (wrappers.has(c.name) && c.name !== 'w:fldSimple') simple(c)
      else reading = changeRuns({ name: 'x', attributes: {}, children: [c] }, (r) => [r], reading).end
    }
  }
  simple(p)
  return out
}
const wordsIn = (e: Element): string => contentOf(e)?.[1] ?? elementsOf(e).map(wordsIn).join('')
export const saidBy = (f: FieldSeat): string => f.results.map(wordsIn).join('').replaceAll(objectCharacter, '')
export function withResults(p: Element, results: ReadonlyMap<Element, string>, again = false): Element {
  const seats = fieldSeats(p).filter((f) => results.has(f.start)), drops = new Set(seats.flatMap((f) => f.results.slice(1))), swaps = new Map(seats.flatMap((f) => { const first = f.results[0]; return first === undefined || f.end === undefined ? [] : [[first, results.get(f.start) ?? ''] as const] }))
  const ends = new Map(seats.flatMap((f) => (f.end !== undefined && f.results.length === 0 ? [[f.end, { text: results.get(f.start) ?? '', separated: f.separated }] as const] : [])))
  const asked = (start: Element): Element => (again && results.has(start) ? withAttributes(start, { 'w:dirty': 'true' }) : start)
  const inRun = (run: Element): readonly Element[] => {
    const look = child(run, 'w:rPr'), out: Element[] = []
    let nodes: Element[] = []
    const flush = (): void => { if (nodes.length > 0) out.push(withChildren(run, [...(look === undefined ? [] : [look]), ...nodes])); nodes = [] }
    for (const node of elementsOf(run)) {
      const swap = swaps.get(node), end = ends.get(node)
      if (node === look || drops.has(node)) continue
      if (swap !== undefined) { nodes.push(...elementsOf(runOf(swap, undefined))); continue }
      if (end !== undefined) { flush(); if (!end.separated) out.push(withChildren(run, [...(look === undefined ? [] : [look]), element('w:fldChar', { 'w:fldCharType': 'separate' })])); out.push(runOf(end.text, look)) }
      nodes.push(asked(node))
    }
    flush()
    return out
  }
  const inside = (parent: Element): Element => withChildren(parent, elementsOf(parent).flatMap((c) => {
    if (c.name === 'w:fldSimple' && results.has(c)) return [withChildren(asked(c), [runOf(results.get(c) ?? '', child(child(c, 'w:r'), 'w:rPr'))])]
    return c.name === 'w:r' ? inRun(c) : wrappers.has(c.name) ? [inside(c)] : [c]
  }))
  return seats.length === 0 ? p : inside(p)
}
export const fieldRuns = (code: string, shown: string, look?: Element, dirty = false): readonly Element[] => [
  element('w:r', {}, [look, element('w:fldChar', { 'w:fldCharType': 'begin', 'w:dirty': dirty ? 'true' : undefined })]), element('w:r', {}, [look, element('w:instrText', { 'xml:space': 'preserve' }, [` ${code} `])]),
  element('w:r', {}, [look, element('w:fldChar', { 'w:fldCharType': 'separate' })]), ...(shown === '' ? [] : [runOf(shown, look)]), element('w:r', {}, [look, element('w:fldChar', { 'w:fldCharType': 'end' })]),
]
