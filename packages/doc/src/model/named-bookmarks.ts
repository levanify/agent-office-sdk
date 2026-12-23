import { withAttributes, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { drawnWords } from './drawn-words.ts'
import { fieldSeats } from './field-results.ts'
import type { BlockId } from './ids.ts'
import { nodesAt } from './inline-tree.ts'
import type { Making } from './making.ts'
import { bookmarksOf } from './reference-numbers.ts'
import { idOf } from './tree.ts'

interface Point {
  readonly id: BlockId
  readonly offset: number
}
export interface Destination {
  readonly name: string
  readonly mark: string
  readonly first: BlockId
  readonly last: BlockId
  readonly from: number
  readonly to: number
}
interface Inbound {
  readonly block: BlockId
  readonly from: number
  readonly to: number
}
const managed = (name: string) => name !== '' && !name.startsWith('_')
export function targetsIn(doc: DocReader) {
  const starts: { readonly point: Point; readonly name: string; readonly mark: string }[] = []
  const ends = new Map<string, Point>()
  const occupied = new Set<string>()
  for (const p of doc.paragraphs) {
    const id = idOf(p)
    if (id === undefined || !doc.holds(p).bookmarks) continue
    for (const [kind, mark, name, offset] of bookmarksOf(p)) {
      occupied.add(mark)
      const point = { id, offset }
      if (kind === 'end') ends.set(mark, point)
      else if (managed(name)) starts.push({ name, mark, point })
    }
  }
  const targets: Destination[] = []
  for (const { name, mark, point } of starts) {
    const end = ends.get(mark)
    if (end) targets.push({ name, mark, first: point.id, last: end.id, from: point.offset, to: end.offset })
  }
  return { targets, occupied, starts }
}
export const bookmarkName = (place: string) => /^bookmark\s+(.+)$/i.exec(place)?.[1]
export function destination(doc: DocReader, name: string) {
  const found = targetsIn(doc).targets.filter((target) => target.name.toLowerCase() === name.toLowerCase())
  return found.length === 1 ? found[0] : undefined
}
export type NamedEntry = ReturnType<typeof namedEntries> extends Generator<infer Entry> ? Entry : never
export function* namedEntries(doc: DocReader) {
  const { targets } = targetsIn(doc)
  const links = new Map<string, Inbound[]>()
  for (const p of doc.paragraphs) {
    const block = idOf(p)
    if (block === undefined) continue
    let prior: Element | undefined
    for (const piece of doc.inline(p).pieces) {
      const name = piece.link?.attributes['w:anchor']
      if (
        name === undefined ||
        !managed(name) ||
        piece.deleted !== undefined ||
        piece.link?.attributes['r:id'] !== undefined
      )
        continue
      const list = links.get(name) ?? []
      const priorRange = prior === piece.link && list.at(-1)?.to === piece.from ? list.pop() : undefined
      list.push({ block, from: priorRange?.from ?? piece.from, to: piece.to })
      links.set(name, list)
      prior = piece.link
    }
  }
  for (const target of targets) {
    const p = doc.find(target.first)
    if (!p) continue
    const inbound = links.get(target.name) ?? []
    links.delete(target.name)
    const text = drawnWords(doc, p, target.from, target.last === target.first ? target.to : undefined)
    yield {
      kind: 'bookmark',
      id: target.first,
      place: 'bookmark ' + target.name,
      text,
      bookmark: { ...target, links: inbound, missing: false as const },
    }
  }
  for (const [name, inbound] of links) {
    const first = inbound[0]
    if (first)
      yield {
        kind: 'bookmark',
        id: first.block,
        place: 'bookmark ' + name,
        text: '',
        bookmark: { name, links: inbound, missing: true as const },
      }
  }
}
function retargetFields(p: Element, prior: string, next: string) {
  const changed = new Map<Element, Element>()
  for (const seat of fieldSeats(p)) {
    const match = /^(?:REF|NOTEREF|PAGEREF)\s+"?([^"\s]+)"?/i.exec(seat.code)
    if (match?.[1] !== prior) continue
    const code = seat.code.replace(/^(\w+\s+"?)[^"\s]+/, '$1' + next)
    if (seat.start.name === 'w:fldSimple') {
      changed.set(seat.start, withAttributes(seat.start, { 'w:instr': code }))
      continue
    }
    let inside = false,
      first = true
    for (const { node } of nodesAt(p)) {
      if (node === seat.start) {
        inside = true
        continue
      }
      if (!inside) continue
      if (node.name === 'w:fldChar') break
      if (node.name === 'w:instrText') {
        changed.set(node, withChildren(node, [first ? ' ' + code + ' ' : '']))
        first = false
      }
    }
  }
  return changed
}
export function changeTarget(making: Making, target: Destination, next: string | null) {
  for (const p of making.doc.paragraphs) {
    const id = idOf(p)
    if (id === undefined) continue
    const fields =
      next !== null && making.doc.holds(p).fields ? retargetFields(p, target.name, next) : new Map<Element, Element>()
    function rewrite(e: Element): Element | undefined {
      if (e.attributes['w:id'] === target.mark) {
        if (e.name === 'w:bookmarkStart') return next === null ? undefined : withAttributes(e, { 'w:name': next })
        if (e.name === 'w:bookmarkEnd' && next === null) return
      }
      const linked =
        next !== null &&
        e.name === 'w:hyperlink' &&
        e.attributes['r:id'] === undefined &&
        e.attributes['w:anchor'] === target.name
      const out = linked ? withAttributes(e, { 'w:anchor': next }) : (fields.get(e) ?? e)
      const children = out.children.map((node) => (typeof node === 'string' ? node : rewrite(node)))
      return children.every((c, i) => out.children[i] === c)
        ? out
        : withChildren(
            out,
            children.filter((c) => c !== undefined),
          )
    }
    const after = rewrite(p)
    if (after && after !== p) making.change(id, () => after)
  }
  return making.steps([])
}
