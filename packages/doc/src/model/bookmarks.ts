import { everyElement, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import { readInline } from './inline.ts'
import type { Making } from './making.ts'
import { bookmark, withMarks } from './marks.ts'
import { bookmarksOf } from './reference-numbers.ts'
import { fresh } from './targets.ts'

export interface Reach {
  readonly from: number
  readonly to: number
}
export const wholeOfParagraph = (p: Element): Reach => ({ from: 0, to: readInline(p).text.length })
export function reservedMarks(doc: DocReader) {
  const names = new Set<string>(),
    numbers = new Set<string>()
  for (const story of doc.stories)
    for (const block of story.blocks) {
      if (!doc.holds(block).bookmarks) continue
      for (const node of everyElement(block)) {
        if (node.name === 'w:bookmarkStart') names.add((node.attributes['w:name'] ?? '').toLowerCase())
        if (node.name === 'w:bookmarkStart' || node.name === 'w:bookmarkEnd') numbers.add(node.attributes['w:id'] ?? '')
      }
    }
  return { names, numbers }
}
export function bookmarkOn(
  making: Making,
  id: BlockId,
  reach: Reach,
  prefix: '_Ref' | '_Toc',
  taken?: ReturnType<typeof reservedMarks>,
): string {
  const p = making.now(id),
    marks = p === undefined ? [] : bookmarksOf(p)
  const there = marks.find(
    ([kind, number, name, at]) =>
      kind === 'start' &&
      name.startsWith(prefix) &&
      at === reach.from &&
      marks.some((m) => m[0] === 'end' && m[1] === number && m[3] === reach.to),
  )
  if (there !== undefined) return there[2]
  const { names, numbers } = taken ?? reservedMarks(making.doc)
  const seed = prefix + fresh(making.context).slice(-32),
    mark = making.number()
  let name = seed,
    number = mark
  for (let i = 1; names.has(name.toLowerCase()); i++) {
    const suffix = 'x' + i.toString(36)
    name = seed.slice(0, 40 - suffix.length) + suffix
  }
  for (let i = 1; numbers.has(number); i++) number = mark + 'x' + i.toString(36)
  names.add(name.toLowerCase())
  numbers.add(number)
  const { start, end } = bookmark(number, name)
  making.change(id, (e) =>
    withMarks(e, [{ range: { first: id, last: id, from: reach.from, to: reach.to }, start: [start], end: [end] }]),
  )
  return name
}
