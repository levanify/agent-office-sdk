import type { NonEmpty } from '@office/core'
import type { Element } from '@office/ooxml'
import { carriedBetween } from './carried-anchors.ts'
import type { DocReader } from './doc.ts'
import type { BlockId } from './ids.ts'
import type { Step } from './steps.ts'
import { insteadOf, putting, seatAfter, seatBefore, type Stretch } from './targets.ts'
import { joinedParagraphs, lookAt, replacedText, splitParagraphAt } from './text-changes.ts'
import { idOf } from './tree.ts'
import { isRefusal } from '@office/core'

export interface Spread { readonly index: number; readonly from: number; readonly to: number }
export function spreadOver(doc: DocReader, paragraphs: readonly Element[], { from, to }: Stretch): readonly Spread[] {
  const out: Spread[] = []
  let at = 0
  for (const [index, p] of paragraphs.entries()) {
    const { length } = doc.inline(p).text
    if (from <= at + length && to >= at && (to > at || from === to || index === 0 || from === at)) out.push({ index, from: Math.max(0, from - at), to: Math.min(length, to - at) })
    at += length + 1
  }
  return from === to ? out.slice(0, 1) : out
}
export function rewritten(doc: DocReader, paragraphs: NonEmpty<Element>, stretch: Stretch, text: string, next: () => BlockId): readonly Element[] {
  const spread = spreadOver(doc, paragraphs, stretch), first = spread[0], last = spread.at(-1), start = paragraphs[first?.index ?? 0] ?? paragraphs[0], end = paragraphs[last?.index ?? 0] ?? start
  if (first === undefined || last === undefined) return paragraphs
  const lines = text.split('\n'), several = first.index !== last.index, look = lookAt(start, first.from, stretch.to > stretch.from)
  const whole = several ? joinedParagraphs(replacedText(start, first.from, first.to, ''), replacedText(end, 0, last.to, '')) : start, until = several ? first.from : first.to
  const made: Element[] = []
  let here = replacedText(whole, first.from, until, lines[0] ?? '', look), at = first.from + (lines[0] ?? '').length
  for (const line of lines.slice(1)) {
    const [left, right] = splitParagraphAt(here, at, next())
    made.push(left)
    here = replacedText(right, 0, 0, line, look)
    at = line.length
  }
  return [...paragraphs.slice(0, first.index), ...made, here, ...paragraphs.slice(last.index + 1)]
}
export function stepsBetween(doc: DocReader, before: readonly Element[], after: readonly Element[]): readonly Step[] {
  const had = new Set(before), known = new Set(before.flatMap((e) => idOf(e) ?? [])), stays = new Set(after.flatMap((e) => idOf(e) ?? []))
  const steps: Step[] = [...carriedBetween(doc, before, after), ...insteadOf(doc, after.filter((e) => { const id = idOf(e); return id !== undefined && known.has(id) && !had.has(e) }))]
  let behind: BlockId | undefined, group: readonly Element[] = []
  const flush = (): void => {
    const [start] = before, first = start === undefined ? undefined : idOf(start), seat = behind !== undefined ? seatAfter(doc, behind) : first === undefined ? undefined : seatBefore(doc, first)
    if (group.length > 0 && seat !== undefined && !isRefusal(seat)) steps.push(putting(seat, group))
    group = []
  }
  for (const e of after) {
    const id = idOf(e)
    if (id !== undefined && known.has(id)) { flush(); behind = id } else group = [...group, e]
  }
  flush()
  const gone = [...known].filter((id) => !stays.has(id))
  return gone.length === 0 ? steps : [...steps, { kind: 'take', ids: gone }]
}
