import type { Element } from '@office/ooxml'
import type { BlockId } from './ids.ts'
import { readInline } from './inline.ts'
import type { Making } from './making.ts'
import { bookmark, withMarks } from './marks.ts'
import { bookmarksOf } from './reference-numbers.ts'
import { fresh } from './targets.ts'

export interface Reach { readonly from: number; readonly to: number }
export const wholeOfParagraph = (p: Element): Reach => ({ from: 0, to: readInline(p).text.length })
export function bookmarkOn(making: Making, id: BlockId, reach: Reach, prefix: '_Ref' | '_Toc'): string {
  const p = making.now(id), marks = p === undefined ? [] : bookmarksOf(p)
  const there = marks.find(([kind, number, name, at]) => kind === 'start' && name.startsWith(prefix) && at === reach.from && marks.some((m) => m[0] === 'end' && m[1] === number && m[3] === reach.to))
  if (there !== undefined) return there[2]
  const name = `${prefix}${fresh(making.context).slice(-32)}`, { start, end } = bookmark(making.number(), name)
  making.change(id, (e) => withMarks(e, [{ range: { first: id, last: id, from: reach.from, to: reach.to }, start: [start], end: [end] }]))
  return name
}
