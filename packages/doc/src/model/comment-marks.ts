import { elementsOf, everyElement, type Element } from '@office/ooxml'
import { betweenMarks, readSpot, writeSpot } from './address.ts'
import { comesToLight, deletedSelection, reachAfter, type Anchor } from './carried-anchors.ts'
import type { DocReader } from './doc.ts'
import { paragraphsIn } from './flow.ts'
import type { BlockId } from './ids.ts'
import type { Step } from './steps.ts'
import { idOf } from './tree.ts'

export function placesOfComments(doc: DocReader): ReadonlyMap<string, BlockId> {
  const out = new Map<string, BlockId>()
  for (const story of doc.stories) {
    const waiting: string[] = []
    for (const b of story.blocks) {
      const id = idOf(b)
      if (b.name === 'w:commentRangeStart') {
        waiting.push(b.attributes['w:id'] ?? '')
        continue
      }
      for (const p of paragraphsIn(b.name === 'w:footnote' || b.name === 'w:endnote' ? elementsOf(b) : [b])) {
        const own = idOf(p) ?? id
        if (own === undefined) continue
        for (const number of waiting.splice(0)) if (!out.has(number)) out.set(number, own)
        for (const e of everyElement(p))
          if (e.name === 'w:commentRangeStart' || e.name === 'w:commentReference') {
            const number = e.attributes['w:id'] ?? ''
            if (!out.has(number)) out.set(number, own)
          }
      }
    }
  }
  return out
}
interface Marked {
  readonly of: Anchor['of']
  readonly block: BlockId
  readonly number: string
  readonly before: Element | undefined
}
export function markedIn(doc: DocReader, steps: readonly Step[]): readonly Marked[] {
  const all = doc.margin.comments.flatMap(({ id, at }): readonly Marked[] => {
    const spot = readSpot(at),
      number = /^c(.+)$/.exec(spot?.inside ?? '')?.[1]
    return spot === undefined || number === undefined
      ? []
      : [{ of: id, block: spot.block, number, before: doc.find(spot.block) }]
  })
  if (all.length === 0) return all
  const changing = new Set<string>(
    steps.flatMap((s) => (s.kind === 'instead' ? [s.of] : s.kind === 'take' ? s.ids : [])),
  )
  return all.filter(({ block }) => (doc.storyOf(block)?.pathTo(block) ?? []).some((e) => changing.has(idOf(e) ?? '')))
}
export function anchorsAtMarks(doc: DocReader, marked: readonly Marked[]): readonly Anchor[] {
  const places = marked.length === 0 ? undefined : placesOfComments(doc)
  return marked.flatMap(({ of, number, before, block: prior }) => {
    const block = places?.get(number)
    if ((block === undefined || block === prior) && before?.name === 'w:p') {
      const after = doc.find(prior),
        range = betweenMarks(doc, before, number)
      if (after?.name === 'w:p' && range !== undefined && range.from < range.to) {
        const old = doc.inline(before).text,
          next = doc.inline(after).text,
          reach = reachAfter(old, next, range),
          isGone =
            (range.to - range.from < old.length && reach.from === reach.to) ||
            comesToLight(doc, { paragraph: before, text: old, ...range }, { paragraph: after, text: next, ...reach })
        if (isGone) return [{ of, at: deletedSelection }]
      }
    }
    return block === undefined ? [] : [{ of, at: writeSpot({ block, inside: `c${number}` }) }]
  })
}
