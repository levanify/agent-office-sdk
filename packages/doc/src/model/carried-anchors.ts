import { Schema } from 'effect'
import { UserText } from '@office/core'
import type { Margin, MarginReader, SourceId } from '@office/draw'
import { everyElement, type Element } from '@office/ooxml'
import { readSpot, writeSpot, type Spot, type TextPart } from './address.ts'
import type { DocReader } from './doc.ts'
import { drawnText } from './drawn-words.ts'
import { markOf, textOffset, type BlockId } from './ids.ts'
import { tagOf } from './inline.ts'
import type { AnchorStep, CarryStep } from './steps.ts'
import { idOf } from './tree.ts'

export const deletedSelection = Schema.decodeUnknownSync(UserText)('deleted-selection')
export type Anchor = Omit<AnchorStep, 'kind'>
export interface AnchorsAfter {
  readonly moved: readonly Anchor[]
  readonly lost: readonly SourceId[]
}
interface Reach {
  readonly from: number
  readonly to: number
}
const anchorsOf = ({ comments, links, sources }: MarginReader): readonly Anchor[] =>
  [...comments, ...links, ...sources].map(({ id, at }) => ({ of: id, at }))
export function setAnchor(margin: Margin, { of, at }: Anchor): Anchor | undefined {
  const comment = margin.comments.find((x) => x.id === of),
    link = margin.links.find((x) => x.id === of),
    source = margin.sources.find((x) => x.id === of),
    there = comment ?? link ?? source
  if (there === undefined || there.at === at) return undefined
  if (comment !== undefined) margin.putComment(comment.id, { ...comment, at })
  if (link !== undefined) margin.putLink(link.id, { ...link, at })
  if (source !== undefined) margin.putSource(source.id, { ...source, at })
  return { of, at: there.at }
}

const half = (text: string, at: number): boolean =>
  /[\uD800-\uDBFF]/.test(text.charAt(at - 1)) && /[\uDC00-\uDFFF]/.test(text.charAt(at))
const placesOf = (text: string, words: string): readonly number[] => {
  const out: number[] = []
  for (let at = text.indexOf(words); at >= 0; at = text.indexOf(words, at + 1)) out.push(at)
  return out
}
export function reachAfter(had: string, has: string, { from, to }: Reach): Reach {
  const most = Math.min(had.length, has.length)
  let start = 0,
    back = 0
  while (start < most && had.charCodeAt(start) === has.charCodeAt(start)) start++
  if (half(had, start) || half(has, start)) start--
  while (back < most - start && had.charCodeAt(had.length - 1 - back) === has.charCodeAt(has.length - 1 - back)) back++
  if (half(had, had.length - back) || half(has, has.length - back)) back--
  const end = had.length - back,
    shift = has.length - had.length
  if (to > start && from < end && to > from) {
    const words = had.slice(from, to),
      before = placesOf(had, words),
      after = placesOf(has, words),
      at = before.length === after.length ? after[before.indexOf(from)] : undefined
    if (at !== undefined) return { from: at, to: at + words.length }
  }
  return {
    from: from >= end ? from + shift : Math.min(from, start),
    to: to <= start ? to : to >= end ? to + shift : end + shift,
  }
}
const placed = (block: BlockId, { from, to }: Reach, text: string): UserText =>
  writeSpot(to > from ? { block, words: { from: textOffset(from), to: textOffset(to), was: markOf(text) } } : { block })

interface Place extends Reach {
  readonly paragraph: Element
  readonly text: string
}
const wordsOf = ({ text, from, to }: Place): string => text.slice(from, to)
export const isDrawn = (doc: DocReader, at: Place): boolean =>
  drawnText(doc, at.paragraph, at.from, at.to) === wordsOf(at)
export const comesToLight = (doc: DocReader, before: Place, after: Place): boolean =>
  wordsOf(before) !== wordsOf(after) && !isDrawn(doc, before) && isDrawn(doc, after)
export const hiddenWhole = (doc: DocReader, paragraph: Element, text: string): Reach | undefined =>
  text.trim() !== '' && drawnText(doc, paragraph).trim() === '' ? { from: 0, to: text.length } : undefined
interface Standing extends Anchor {
  readonly block: BlockId
  readonly words: TextPart | undefined
}
export function anchorsAfter(doc: DocReader, before: Element, after: Element): AnchorsAfter {
  const standing = anchorsOf(doc.margin).flatMap((a): readonly Standing[] => {
    const spot = readSpot(a.at)
    return spot === undefined || spot.drawing !== undefined || spot.inside !== undefined
      ? []
      : [{ ...a, block: spot.block, words: spot.words }]
  })
  if (standing.length === 0) return { moved: [], lost: [] }
  const wanted = new Set<string>(standing.map((a) => a.block)),
    textsIn = (e: Element): ReadonlyMap<string, Omit<Place, keyof Reach>> =>
      new Map(
        [...everyElement(e)].flatMap((p) => {
          const id = p.name === 'w:p' ? idOf(p) : undefined
          return id === undefined || !wanted.has(id) ? [] : [[id, { paragraph: p, text: doc.inline(p).text }] as const]
        }),
      )
  const had = textsIn(before),
    has = textsIn(after)
  const moved: Anchor[] = [],
    lost: SourceId[] = []
  for (const { of, block, words: named } of standing) {
    const old = had.get(block),
      next = has.get(block)
    if (old === undefined || next === undefined || old.text === next.text) continue
    if (named !== undefined && markOf(old.text) !== named.was) continue
    const words = named ?? hiddenWhole(doc, old.paragraph, old.text)
    const reach = words === undefined ? { from: 0, to: next.text.length } : reachAfter(old.text, next.text, words),
      isGone =
        (words !== undefined && reach.to <= reach.from) ||
        comesToLight(doc, { ...old, ...(words ?? { from: 0, to: old.text.length }) }, { ...next, ...reach }),
      source = isGone ? doc.margin.sources.find((s) => s.id === of) : undefined
    if (source !== undefined) lost.push(source.id)
    else if (isGone && doc.margin.comments.some((c) => c.id === of)) moved.push({ of, at: deletedSelection })
    else if (words !== undefined) moved.push({ of, at: placed(block, reach, next.text) })
  }
  return { moved, lost }
}

function seatIn(doc: DocReader, p: Element, { drawing, inside }: Spot): number | undefined {
  return doc
    .inline(p)
    .pieces.find(({ controls, node }) =>
      drawing === undefined
        ? controls.some((c) => tagOf(c) === `office:${inside ?? ''}`)
        : [...everyElement(node)].some((e) => e.name === 'wp:docPr' && e.attributes['id'] === drawing),
    )?.from
}
export function anchorsCarried(doc: DocReader, step: CarryStep): readonly Anchor[] {
  const p = doc.find(step.block),
    text = p?.name === 'w:p' ? doc.inline(p).text : undefined
  if (p === undefined || text === undefined || markOf(text) !== step.was) return []
  const whole = step.from === 0 && step.to === text.length,
    next = (from: number, to: number): UserText =>
      writeSpot(
        from >= to || (step.now === step.was && to - from === text.length)
          ? { block: step.into }
          : { block: step.into, words: { from: textOffset(from), to: textOffset(to), was: step.now } },
      )
  return anchorsOf(doc.margin).flatMap(({ of, at }): readonly Anchor[] => {
    const spot = readSpot(at)
    if (spot?.block !== step.block) return []
    if (spot.inside !== undefined || spot.drawing !== undefined) {
      const seat = whole ? 0 : seatIn(doc, p, spot)
      return seat === undefined || seat < step.from || (!whole && seat >= step.to)
        ? []
        : [{ of, at: writeSpot({ ...spot, block: step.into }) }]
    }
    const words =
      spot.words?.was === step.was
        ? spot.words
        : whole && !(step.back === true && spot.words === undefined)
          ? { from: 0, to: text.length }
          : undefined
    return words === undefined || words.from < step.from || words.to > step.to
      ? []
      : [{ of, at: next(words.from - step.from + step.at, words.to - step.from + step.at) }]
  })
}
export const carriedBack = ({ block, was, from, to, into, at, now, back }: CarryStep): CarryStep => ({
  kind: 'carry',
  block: into,
  was: now,
  from: at,
  to: textOffset(at + to - from),
  into: block,
  at: from,
  now: was,
  ...(back === true ? {} : { back: true }),
})

interface TextBlock {
  readonly id: BlockId
  readonly text: string
}
const textBlock = (doc: DocReader, e: Element): TextBlock | undefined => {
  const id = e.name === 'w:p' ? idOf(e) : undefined
  return id === undefined ? undefined : { id, text: doc.inline(e).text }
}
const sharedStart = (a: string, b: string): number => {
  let i = 0
  while (i < a.length && a.charCodeAt(i) === b.charCodeAt(i)) i++
  return i
}
const sharedEnd = (a: string, b: string): number => {
  let i = 0
  while (i < a.length && i < b.length && a.charCodeAt(a.length - 1 - i) === b.charCodeAt(b.length - 1 - i)) i++
  return i
}
const carry = (old: TextBlock, from: number, to: number, next: TextBlock, at: number): readonly CarryStep[] =>
  old.id === next.id || (from === to && old.text !== '')
    ? []
    : [
        {
          kind: 'carry',
          block: old.id,
          was: markOf(old.text),
          from: textOffset(from),
          to: textOffset(to),
          into: next.id,
          at: textOffset(at),
          now: markOf(next.text),
        },
      ]
function carriedIn(doc: DocReader, before: readonly Element[], after: readonly Element[]): readonly CarryStep[] {
  const old = before.flatMap((e) => textBlock(doc, e) ?? []),
    next = after.flatMap((e) => textBlock(doc, e) ?? []),
    [firstOld] = old,
    [firstNext] = next,
    lastOld = old.at(-1),
    lastNext = next.at(-1)
  if (
    firstOld === undefined ||
    firstNext === undefined ||
    lastOld === undefined ||
    lastNext === undefined ||
    (old.length === 1 && next.length === 1) ||
    (lastOld.text === '' && next.some((e) => e.id === lastOld.id))
  )
    return []
  const start = sharedStart(firstOld.text, firstNext.text),
    end = sharedEnd(lastOld.text, lastNext.text),
    most = old.length === 1 ? lastOld.text.length - start : next.length === 1 ? lastNext.text.length - start : end,
    back = Math.min(end, most)
  return [
    ...carry(firstOld, 0, start, firstNext, 0),
    ...carry(lastOld, lastOld.text.length - back, lastOld.text.length, lastNext, lastNext.text.length - back),
  ]
}
export function carriedBetween(
  doc: DocReader,
  before: readonly Element[],
  after: readonly Element[],
): readonly CarryStep[] {
  const stay = new Set(after),
    had = new Set(before),
    out: CarryStep[] = []
  let i = 0,
    j = 0
  while (i < before.length || j < after.length) {
    const old: Element[] = [],
      next: Element[] = []
    for (let e = before[i]; e !== undefined && !stay.has(e); e = before[++i]) old.push(e)
    for (let e = after[j]; e !== undefined && !had.has(e); e = after[++j]) next.push(e)
    out.push(...carriedIn(doc, old, next))
    i++
    j++
  }
  return out
}
