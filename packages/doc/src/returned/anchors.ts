import { Schema } from 'effect'
import { UserText } from '@office/core'
import { everyElement, type Element } from '@office/ooxml'
import { readSpot, writeSpot } from '../model/address.ts'
import { comesToLight, deletedSelection, hiddenWhole } from '../model/carried-anchors.ts'
import type { DocReader } from '../model/doc.ts'
import { markOf, textOffset, type BlockId } from '../model/ids.ts'
import { readInline } from '../model/inline.ts'
import type { Step } from '../model/steps.ts'
import { idOf } from '../model/tree.ts'
import type { Bead } from './beads.ts'
import type { Anchored } from './comparison.ts'
import type { Ask } from './findings.ts'
import type { Placed, Strung } from './paragraph-changes.ts'
const readUserText = Schema.decodeUnknownSync(UserText)

export interface Moved {
  readonly steps: readonly Step[]
  readonly asks: readonly Ask[]
  readonly comments: readonly Anchored[]
}
const isGone = ({ around }: Bead): boolean => around.some((e) => e.name === 'w:del' || e.name === 'w:moveFrom')
const lengthOf = (b: Bead): number =>
  isGone(b)
    ? 0
    : b.kind === 'letter'
      ? 1
      : b.items.reduce(
          (n, { run, node }) =>
            n +
            (run === undefined
              ? readInline({ name: 'w:p', attributes: {}, children: [node] })
              : readInline({ name: 'w:p', attributes: {}, children: [{ ...run, children: [node] }] })
            ).text.length,
          0,
        )
const fieldLength = (b: Bead): number =>
  b.items.length > 1
    ? readInline({
        name: 'w:p',
        attributes: {},
        children: b.items.map(({ run, node }) => (run === undefined ? node : { ...run, children: [node] })),
      }).text.length
    : lengthOf(b)
interface Span {
  readonly paragraph: number
  readonly from: number
  readonly to: number
}
export function spans(all: Strung): ReadonlyMap<Placed, Span> {
  const out = new Map<Placed, Span>(),
    at = new Map<number, number>()
  for (const x of all) {
    const from = at.get(x.paragraph) ?? 0,
      to = from + (isGone(x.bead) ? 0 : fieldLength(x.bead))
    at.set(x.paragraph, to)
    out.set(x, { paragraph: x.paragraph, from, to })
  }
  return out
}
const holds = (p: Element, inside: string): boolean =>
  [...everyElement(p)].some(
    (e) =>
      (/^w:comment(RangeStart|Reference)$/.test(e.name) && `c${e.attributes['w:id'] ?? ''}` === inside) ||
      e.attributes['w:val'] === `office:${inside}`,
  )

export function anchorsMoved(
  doc: DocReader,
  before: readonly Element[],
  after: readonly Element[],
  beads: readonly (readonly Bead[])[],
  from: ReadonlyMap<Bead, Placed>,
  all: Strung,
): Moved {
  const ids = before.map(idOf),
    { comments, sources, links } = doc.margin,
    here = (at: string): boolean => ids.includes(readSpot(at)?.block),
    wanted = [...comments, ...sources, ...links].filter((x) => here(x.at))
  if (wanted.length === 0) return { steps: [], asks: [], comments: [] }
  const old = spans(all),
    now = spans(beads.flatMap((list, paragraph) => list.map((bead) => ({ bead, paragraph })))),
    placed = new Map<Placed, Span>()
  for (const [{ bead }, span] of now) {
    const was = from.get(bead)
    if (was !== undefined) placed.set(was, span)
  }
  const nextAt = (at: string): { readonly at: string; readonly whole: boolean } | undefined => {
    const spot = readSpot(at),
      index = spot === undefined ? -1 : ids.indexOf(spot.block),
      p = before[index]
    if (spot === undefined || p === undefined) return undefined
    const stays = after.find((e) => idOf(e) === spot.block),
      text = readInline(p).text
    const home = (paragraph: number): BlockId | undefined => {
      const e = after[paragraph]
      return e === undefined ? undefined : idOf(e)
    }
    const alone = spot.inside === undefined && spot.drawing === undefined && p.name === 'w:p',
      words = spot.words ?? (alone ? hiddenWhole(doc, p, text) : undefined)
    if (words !== undefined && (spot.words === undefined || markOf(text) === spot.words.was)) {
      const { from: start, to: end } = words,
        kept = all.flatMap((x) => {
          const was = old.get(x),
            is = placed.get(x)
          return was?.paragraph === index && was.from >= start && was.to <= end && was.to > was.from && is !== undefined
            ? [is]
            : []
        }),
        [first] = kept
      const these = kept.filter((s) => s.paragraph === first?.paragraph),
        block = first === undefined ? undefined : home(first.paragraph),
        now = first === undefined ? '' : readInline(after[first.paragraph] ?? p).text
      if (first !== undefined && block !== undefined) {
        const low = Math.min(...these.map((s) => s.from)),
          high = Math.max(...these.map((s) => s.to))
        return {
          at: writeSpot({ block, words: { from: textOffset(low), to: textOffset(high), was: markOf(now) } }),
          whole: true,
        }
      }
    }
    const { inside } = spot,
      holder =
        inside !== undefined
          ? after.find((e) => holds(e, inside))
          : spot.drawing !== undefined
            ? after.find((e) =>
                [...everyElement(e)].some((x) => x.name === 'wp:docPr' && x.attributes['id'] === spot.drawing),
              )
            : undefined,
      held = holder === undefined ? undefined : idOf(holder)
    if (held !== undefined) return { at: writeSpot({ ...spot, block: held }), whole: true }
    if (stays !== undefined)
      return {
        at: spot.block,
        whole: spot.words === undefined && spot.inside === undefined && spot.drawing === undefined,
      }
    const most = new Map<number, number>()
    for (const x of all) {
      const is = placed.get(x)
      if (x.paragraph === index && is !== undefined) most.set(is.paragraph, (most.get(is.paragraph) ?? 0) + 1)
    }
    const block = home([...most].sort(([, a], [, b]) => b - a)[0]?.[0] ?? 0)
    return block === undefined ? undefined : { at: block, whole: spot.words === undefined }
  }
  const spanOf = (all: readonly Element[], at: string) => {
    const spot = readSpot(at),
      paragraph = all.find((e) => idOf(e) === spot?.block)
    if (spot === undefined || paragraph?.name !== 'w:p' || spot.inside !== undefined || spot.drawing !== undefined)
      return undefined
    const { text } = readInline(paragraph)
    return { paragraph, text, ...(spot.words ?? { from: 0, to: text.length }) }
  }
  const showsWhatWasHidden = (was: string, is: string | undefined): boolean => {
    const old = spanOf(before, was),
      next = is === undefined ? undefined : spanOf(after, is)
    return old !== undefined && next !== undefined && comesToLight(doc, old, next)
  }
  const steps: Step[] = [],
    asks: Ask[] = [],
    anchored: Anchored[] = []
  const place = (at: string) => doc.placeOf(readSpot(at)?.block ?? doc.body.id)
  for (const c of comments.filter((x) => here(x.at))) {
    const next = nextAt(c.at)
    if (showsWhatWasHidden(c.at, next?.at)) {
      anchored.push({ id: c.id, at: deletedSelection })
      if (c.open)
        asks.push({
          place: place(c.at),
          why: 'The hidden words that this comment stood on were replaced in Office. The comment now stands on no words',
        })
      continue
    }
    if (next !== undefined && next.at !== c.at) anchored.push({ id: c.id, at: next.at })
    if (next?.whole === false && c.open)
      asks.push({
        place: place(c.at),
        why: 'The words that this comment stood on were replaced in Office. The comment now stands on the whole paragraph',
      })
  }
  for (const s of sources.filter((x) => here(x.at))) {
    const next = nextAt(s.at)
    if (showsWhatWasHidden(s.at, next?.at)) {
      steps.push({ kind: 'source', id: s.id, source: null })
      asks.push({
        place: place(s.at),
        why: 'The hidden words that this source stood for were replaced in Office, so the source was taken away',
      })
      continue
    }
    if (next !== undefined && next.at !== s.at)
      steps.push({ kind: 'source', id: s.id, source: { ...s, at: readUserText(next.at) } })
    if (next?.whole === false)
      asks.push({
        place: place(s.at),
        why: 'The words that this source stood for were replaced in Office. Check whether the source still fits',
      })
  }
  for (const l of links.filter((x) => here(x.at) && after.some((e) => holds(e, x.id)))) {
    const next = nextAt(l.at)
    if (next !== undefined && next.at !== l.at)
      steps.push({ kind: 'link', id: l.id, link: { ...l, at: readUserText(next.at) } })
  }
  return { steps, asks, comments: anchored }
}
