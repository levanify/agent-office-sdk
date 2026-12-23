import { child, element, elementsOf, withChildren, type Element, type Node } from '@office/ooxml'
import { changeRuns, insertAt, splitAt } from '../model/inline-tree.ts'
import { contentOf, readInline, wrappers } from '../model/inline.ts'
import { asDeleted } from '../model/tracked.ts'
import { drop, put } from '../model/tree.ts'
import { sharedWords } from '../read/word-changes.ts'

export interface Tracker {
  readonly mark: (kind: 'w:ins' | 'w:del', children?: readonly Element[]) => Element
  readonly hasStyle: (id: string | undefined) => boolean
  readonly leftOut: () => void
}
interface Change {
  readonly left: readonly [number, number]
  readonly right: readonly [number, number]
}
const written: ReadonlySet<string> = new Set([
  'w:t',
  'w:tab',
  'w:br',
  'w:cr',
  'w:noBreakHyphen',
  'w:softHyphen',
  'w:sym',
])
const silent: ReadonlySet<string> = new Set([
  'w:rPr',
  'w:fldChar',
  'w:instrText',
  'w:lastRenderedPageBreak',
  'w:commentReference',
])
const isMaths = ({ name }: Element): boolean => name === 'm:oMath' || name === 'm:oMathPara'
const isCounted = (e: Element): boolean => e.name === 'w:r' || isMaths(e)
export const textOf = (p: Element): string => readInline(p).text

export function ownStyle(properties: Element | undefined, name: string, { hasStyle }: Tracker): readonly Element[] {
  if (properties === undefined) return []
  return [hasStyle(child(properties, name)?.attributes['w:val']) ? properties : drop(properties, name)]
}
function runsIn(p: Element, from: number, to: number): ReadonlySet<Element> {
  const found = new Set<Element>()
  changeRuns(p, (run, start, end) => {
    if (start >= from && end <= to && (end > start || (from === 0 && to === Infinity))) found.add(run)
    return [run]
  })
  return found
}
function removedRuns(p: Element, runs: ReadonlySet<Element>, tracker: Tracker): readonly Element[] {
  const kept: Element[] = []
  changeRuns(p, (run) => {
    if (!runs.has(run)) return [run]
    const inside = elementsOf(run),
      words = isMaths(run) ? [] : inside.filter((e) => written.has(e.name))
    if (isMaths(run) || inside.some((e) => !written.has(e.name) && !silent.has(e.name) && contentOf(e) !== undefined))
      tracker.leftOut()
    if (words.length > 0)
      kept.push(asDeleted(element('w:r', {}, [...ownStyle(child(run, 'w:rPr'), 'w:rStyle', tracker), ...words])))
    return [run]
  })
  return kept.length === 0 ? [] : [tracker.mark('w:del', kept)]
}
function insertedRuns(parent: Element, runs: ReadonlySet<Element>, tracker: Tracker): Element {
  const out: Node[] = []
  let open: Element[] = []
  const close = (): void => {
    if (open.length > 0) out.push(tracker.mark('w:ins', open))
    open = []
  }
  for (const c of parent.children) {
    if (typeof c !== 'string' && isCounted(c) && runs.has(c)) {
      open.push(c)
      continue
    }
    close()
    out.push(typeof c !== 'string' && wrappers.has(c.name) ? insertedRuns(c, runs, tracker) : c)
  }
  close()
  return withChildren(parent, out)
}
export function withMark(p: Element, kind: 'w:ins' | 'w:del', tracker: Tracker): Element {
  const properties = child(p, 'w:pPr') ?? element('w:pPr'),
    look = child(properties, 'w:rPr') ?? element('w:rPr'),
    marked = put(properties, withChildren(look, [tracker.mark(kind), ...look.children]))
  return withChildren(p, [marked, ...elementsOf(p).filter((c) => c.name !== 'w:pPr')])
}
export const insertedParagraph = (p: Element, tracker: Tracker): Element =>
  withMark(insertedRuns(p, runsIn(p, 0, Infinity), tracker), 'w:ins', tracker)
export function removedParagraph(p: Element, tracker: Tracker): Element {
  const [properties] = ownStyle(child(p, 'w:pPr'), 'w:pStyle', tracker),
    look = properties === undefined ? [] : [drop(properties, 'w:numPr', 'w:sectPr', 'w:rPr')]
  return withMark(element('w:p', {}, [...look, ...removedRuns(p, runsIn(p, 0, Infinity), tracker)]), 'w:del', tracker)
}
function changesBetween(before: string, after: string): readonly Change[] {
  const out: Change[] = []
  let old = 0,
    now = 0
  for (const word of [...sharedWords(before, after), { before: before.length, after: after.length, length: 0 }]) {
    const a = before.slice(old, word.before),
      b = after.slice(now, word.after),
      most = Math.min(a.length, b.length)
    let head = 0,
      tail = 0
    while (head < most && a[head] === b[head]) head++
    while (tail < most - head && a[a.length - 1 - tail] === b[b.length - 1 - tail]) tail++
    if (a !== b) out.push({ left: [old + head, word.before - tail], right: [now + head, word.after - tail] })
    old = word.before + word.length
    now = word.after + word.length
  }
  return out
}
function touchesField(p: Element, ranges: readonly (readonly [number, number])[]): boolean {
  if (elementsOf(p).some((c) => c.name === 'w:fldSimple')) return true
  let touches = false
  changeRuns(p, (run, from, to, fields) => {
    const isField = fields !== 1 || elementsOf(run).some((c) => c.name === 'w:fldChar')
    if (isField && ranges.some(([start, end]) => from <= end && to >= start)) touches = true
    return [run]
  })
  return touches
}
export function changedParagraph(left: Element, right: Element, tracker: Tracker): readonly Element[] {
  const [before, after] = [textOf(left), textOf(right)],
    changes = changesBetween(before, after)
  if (changes.length === 0) return [right]
  if (
    touchesField(
      left,
      changes.map((c) => c.left),
    ) ||
    touchesField(
      right,
      changes.map((c) => c.right),
    )
  )
    return [removedParagraph(left, tracker), insertedParagraph(right, tracker)]
  const cut = (p: Element, ranges: readonly (readonly [number, number])[]): Element =>
      ranges.flat().reduce((e, at) => splitAt(e, at), p),
    old = cut(
      left,
      changes.map((c) => c.left),
    ),
    now = cut(
      right,
      changes.map((c) => c.right),
    ),
    added = new Set(changes.flatMap(({ right: [from, to] }) => (to > from ? [...runsIn(now, from, to)] : [])))
  return [
    changes.reduce(
      (p, { left: [from, to], right: [at] }) =>
        to > from ? insertAt(p, at, removedRuns(old, runsIn(old, from, to), tracker)) : p,
      insertedRuns(now, added, tracker),
    ),
  ]
}
