import { KeptXml, listOf, record } from '@office/core'
import { child, elementsOf, mapElements, withAttributes, type Element } from '@office/ooxml'
import { z } from 'zod'
import type { DocReader } from './doc.ts'
import { drawnWords } from './drawn-words.ts'
import { fieldSeats, saidBy, withResults, type FieldSeat } from './field-results.ts'
import { BlockId } from './ids.ts'
import { fieldName, fieldWords, wrappers } from './inline.ts'
import { changeRuns } from './inline-tree.ts'
import { numberText } from './number-text.ts'
import type { ListLabel } from './numbering.ts'
import { tableAnswers } from './table-values.ts'
import { Anchored, keptXml } from './steps.ts'
import { idOf, sameTree, valueOf, wholeOf } from './tree.ts'

const SettledStretch = record({ gone: listOf(BlockId), xml: KeptXml })
export type SettledStretch = z.infer<typeof SettledStretch>
export const SettledBlocks = record({
  blocks: listOf(record({ block: BlockId, xml: KeptXml })),
  shown: z.literal('to all').optional(),
  anchors: listOf(Anchored).optional(),
  stretches: listOf(SettledStretch).optional(),
  first: z.literal('stretches').optional(),
})
export type SettledBlocks = z.infer<typeof SettledBlocks>
export const lostReference = 'Error! Reference source not found.'
const formats: ReadonlyMap<string, string> = new Map([
  ['ARABIC', 'decimal'],
  ['ROMAN', 'upperRoman'],
  ['roman', 'lowerRoman'],
  ['ALPHABETIC', 'upperLetter'],
  ['alphabetic', 'lowerLetter'],
])
const known: ReadonlySet<string> = new Set(['\\*', '\\f', '\\h', '\\r', '\\c', '\\n', '\\s', '\\w', '\\t'])

interface Bookmark {
  readonly mark: string
  readonly paragraph: Element
  readonly from: number
  readonly to: number | undefined
  readonly label: ListLabel | undefined
}
export type Numbers = ReadonlyMap<string, string>
interface Place {
  readonly key: string
  readonly paragraph: Element
  readonly seat: FieldSeat
  readonly name: string
  readonly words: readonly string[]
}
export function bookmarksOf(
  p: Element,
): readonly (readonly [kind: 'start' | 'end', id: string, name: string, at: number])[] {
  const out: (readonly ['start' | 'end', string, string, number])[] = []
  let reading = { at: 0, fields: 1 }
  const walk = (parent: Element): void => {
    for (const c of elementsOf(parent)) {
      if (c.name === 'w:bookmarkStart')
        out.push(['start', c.attributes['w:id'] ?? '', c.attributes['w:name'] ?? '', reading.at])
      else if (c.name === 'w:bookmarkEnd') out.push(['end', c.attributes['w:id'] ?? '', '', reading.at])
      else if (wrappers.has(c.name) && c.name !== 'w:del' && c.name !== 'w:moveFrom') walk(c)
      else reading = changeRuns({ name: 'x', attributes: {}, children: [c] }, (r) => [r], reading).end
    }
  }
  walk(p)
  return out
}
const switchAfter = (words: readonly string[], name: string): string | undefined => {
  const at = words.indexOf(name)
  return at < 0 ? undefined : words[at + 1]
}

const deepest = 100,
  longest = 20_000
const isKnown = (words: readonly string[]): boolean => words.every((w) => !w.startsWith('\\') || known.has(w))
const otherParagraphs = (doc: DocReader): readonly Element[] =>
  doc.stories
    .filter((s) => s.path !== doc.main)
    .flatMap((s) => s.blocks)
    .flatMap((b) => (b.name === 'w:footnote' || b.name === 'w:endnote' ? elementsOf(b) : [b]))
    .flatMap(doc.paragraphsOf)

interface Found {
  readonly places: readonly Place[]
  readonly bookmarks: ReadonlyMap<string, Bookmark>
}
function foundIn(doc: DocReader): Found {
  const places: Place[] = [],
    bookmarks = new Map<string, Bookmark>(),
    open = new Map<string, readonly [name: string, paragraph: Element]>()
  for (const p of [...doc.paragraphs, ...otherParagraphs(doc)]) {
    const holds = doc.holds(p),
      id = holds.bookmarks || holds.fields ? idOf(p) : undefined
    if (id === undefined) continue
    if (holds.bookmarks)
      for (const [kind, mark, name, at] of bookmarksOf(p)) {
        if (kind === 'start') {
          if (!bookmarks.has(name)) {
            open.set(mark, [name, p])
            bookmarks.set(name, { mark, paragraph: p, from: at, to: undefined, label: doc.label(id) })
          }
          continue
        }
        const [of = '', begun] = open.get(mark) ?? [],
          known = bookmarks.get(of)
        if (begun === p && known !== undefined) bookmarks.set(of, { ...known, to: at })
      }
    if (holds.fields)
      fieldSeats(p).forEach((seat, nth) =>
        places.push({
          key: `${id} ${nth}`,
          paragraph: p,
          seat,
          name: fieldName(seat.code),
          words: fieldWords(seat.code),
        }),
      )
  }
  return { places, bookmarks }
}
function seriesNumbers(doc: DocReader, places: readonly Place[]): Numbers {
  if (!places.some((p) => p.name === 'SEQ')) return new Map()
  const { paragraphs } = doc,
    out = new Map<string, string>(),
    counts = new Map<string, number>(),
    since = new Map<string, number>(),
    order = new Map(paragraphs.map((p, i) => [p, i])),
    heading = new Map<Element, number>()
  if (places.some((x) => x.seat.code.includes('\\s')))
    for (const p of paragraphs) {
      const at = doc.formatting.paragraph(p).outline
      if (at !== undefined) heading.set(p, at + 1)
    }
  for (const { key, paragraph, name, words } of places) {
    const at = order.get(paragraph),
      series = words[1] ?? ''
    if (name !== 'SEQ' || at === undefined || !isKnown(words)) continue
    const reset = wholeOf(switchAfter(words, '\\s')),
      from = since.get(series) ?? 0
    if (reset !== undefined && paragraphs.slice(from, at + 1).some((p) => (heading.get(p) ?? 99) <= reset))
      counts.set(series, 0)
    since.set(series, at)
    const fixed = wholeOf(switchAfter(words, '\\r')),
      now = fixed ?? (words.includes('\\c') ? (counts.get(series) ?? 0) : (counts.get(series) ?? 0) + 1)
    counts.set(series, now)
    out.set(
      key,
      words.includes('\\h') ? '' : numberText(now, formats.get(switchAfter(words, '\\*') ?? 'ARABIC') ?? 'decimal'),
    )
  }
  return out
}
function numberOf({ label }: Bookmark, words: readonly string[]): string | undefined {
  if (label === undefined || label.text === '') return '0'
  return words.includes('\\n') || label.depth === 0 || label.level.text.includes('%1')
    ? label.text.replace(/\.$/, '')
    : undefined
}

export function referenceNumbers(doc: DocReader): Numbers {
  const { places, bookmarks } = foundIn(doc)
  if (places.length === 0) return new Map()
  const out = new Map(seriesNumbers(doc, places)),
    notes = places.some((x) => x.name === 'NOTEREF') ? noteNumbers(doc) : undefined,
    inParagraph = Map.groupBy(places, (x) => x.paragraph),
    done = new Set<Place>(),
    round = new Set<Place>(),
    open: Place[] = []
  const textOf = (bookmark: Bookmark): string => {
    const inside = (inParagraph.get(bookmark.paragraph) ?? []).filter(
      ({ seat: { at } }) => at >= bookmark.from && (bookmark.to === undefined || at < bookmark.to),
    )
    inside.forEach(settle)
    return textBetween(
      doc,
      bookmark,
      new Map(
        inside.flatMap((x) => {
          const shown = out.get(x.key)
          return shown === undefined ? [] : [[x.seat.start, shown] as const]
        }),
      ),
    )
  }
  const shownFor = ({ name, words }: Place): string | undefined => {
    const bookmark = bookmarks.get(words[1] ?? '')
    if (name === 'NOTEREF') {
      const piece =
        bookmark === undefined
          ? undefined
          : doc
              .inline(bookmark.paragraph)
              .pieces.find((n) => n.kind === 'note' && n.from >= bookmark.from && n.to <= (bookmark.to ?? n.to))
      return notes === undefined
        ? undefined
        : ((piece === undefined ? undefined : notes.get(piece.node)) ?? lostReference)
    }
    if (bookmark === undefined) return lostReference
    return words.some((w) => w === '\\r' || w === '\\n' || w === '\\w') ? numberOf(bookmark, words) : textOf(bookmark)
  }
  const settle = (x: Place): void => {
    const again = open.indexOf(x)
    if (again >= 0) open.slice(again).forEach((o) => round.add(o))
    if (
      again >= 0 ||
      open.length > deepest ||
      done.has(x) ||
      (x.name !== 'NOTEREF' && (x.name !== 'REF' || !isKnown(x.words)))
    )
      return
    open.push(x)
    const shown = shownFor(x)
    open.pop()
    done.add(x)
    if (shown !== undefined && shown.length <= longest && !round.has(x)) out.set(x.key, shown)
  }
  const tables = new Set<Element>()
  for (const place of places) {
    if (!place.seat.code.startsWith('=')) continue
    const id = idOf(place.paragraph)
    const table =
      id === undefined
        ? undefined
        : doc
            .storyOf(id)
            ?.pathTo(id)
            .findLast((e) => e.name === 'w:tbl')
    if (table !== undefined) tables.add(table)
  }
  for (const table of tables) for (const [key, value] of tableAnswers(doc, table)) out.set(key, value)
  places.forEach(settle)
  return out
}
function noteNumbers(doc: DocReader): ReadonlyMap<Element, string> | undefined {
  const path = doc.related('settings'),
    own = child(path === undefined ? undefined : doc.tree(path), 'w:footnotePr'),
    restarts = valueOf(own, 'w:numRestart') ?? 'continuous',
    format = valueOf(own, 'w:numFmt') ?? 'decimal',
    start = wholeOf(valueOf(own, 'w:numStart')) ?? 1
  if (restarts !== 'continuous' || doc.sections.some((s) => child(s.properties, 'w:footnotePr') !== undefined))
    return undefined
  const out = new Map<Element, string>()
  for (const p of doc.paragraphs)
    if (doc.holds(p).notes)
      for (const x of doc.inline(p).pieces)
        if (
          x.kind === 'note' &&
          x.node.name === 'w:footnoteReference' &&
          x.node.attributes['w:customMarkFollows'] === undefined
        )
          out.set(x.node, numberText(start + out.size, format))
  return out
}
function textBetween(
  doc: DocReader,
  { mark, paragraph, from, to }: Bookmark,
  results: ReadonlyMap<Element, string>,
): string {
  if (results.size === 0) return drawnWords(doc, paragraph, from, to)
  const next = withResults(paragraph, results),
    shift = doc.inline(next).text.length - doc.inline(paragraph).text.length
  return drawnWords(
    doc,
    next,
    from,
    bookmarksOf(next).find((m) => m[0] === 'end' && m[1] === mark)?.[3] ?? (to === undefined ? undefined : to + shift),
  )
}
export interface SettledNumbers {
  readonly before: SettledBlocks
  readonly after: SettledBlocks
  readonly count: number
}
export type Stood = ReadonlyMap<BlockId, Element>
const withoutPendingPages = (p: Element) =>
  mapElements(p, (e) =>
    (e.name === 'w:fldChar' || e.name === 'w:fldSimple') && e.attributes['w:dirty'] !== undefined
      ? withAttributes(e, { 'w:dirty': undefined })
      : e,
  )
function keptResults(doc: DocReader, stood: Stood): Numbers {
  const out = new Map<string, string>()
  for (const [id, before] of stood) {
    const now = doc.find(id)
    if (now?.name !== 'w:p') continue
    const had = fieldSeats(before),
      changed = fieldSeats(now).flatMap((seat, nth) => {
        const old = had[nth]
        if (old?.code !== seat.code) return []
        const prior = saidBy(old),
          next = saidBy(seat)
        return prior === next ? [] : [{ nth, old, seat, prior, next }]
      })
    if (changed.length === 0) continue
    const forward = withResults(before, new Map(changed.map((c) => [c.old.start, c.next])))
    if (sameTree(withoutPendingPages(forward), withoutPendingPages(now))) continue
    const back = withResults(now, new Map(changed.map((c) => [c.seat.start, c.prior])))
    if (sameTree(withoutPendingPages(back), withoutPendingPages(before))) continue
    for (const c of changed) out.set(id + ' ' + c.nth, c.prior)
  }
  return out
}
export function settledNumbers(doc: DocReader, was: Numbers, now: Numbers, stood: Stood): SettledNumbers | undefined {
  const byBlock = new Map<BlockId, Map<number, string>>(),
    kept = keptResults(doc, stood)
  for (const [key, next] of now) {
    const shown = was.get(key) === next ? kept.get(key) : next
    if (shown === undefined) continue
    const [block = '', nth = ''] = key.split(' '),
      id = BlockId.parse(block),
      mine = byBlock.get(id) ?? new Map<number, string>()
    byBlock.set(id, mine.set(Number(nth), shown))
  }
  const before: SettledBlocks['blocks'][number][] = [],
    after: SettledBlocks['blocks'][number][] = []
  for (const [block, texts] of byBlock) {
    const p = doc.find(block),
      seats = p === undefined ? [] : fieldSeats(p),
      next =
        p === undefined
          ? undefined
          : withResults(
              p,
              new Map(
                seats.flatMap((f, nth) => {
                  const shown = texts.get(nth)
                  return shown === undefined ? [] : [[f.start, shown] as const]
                }),
              ),
            )
    if (p === undefined || next === undefined || doc.inline(p).text === doc.inline(next).text) continue
    before.push({ block, xml: keptXml(p) })
    after.push({ block, xml: keptXml(next) })
  }
  return after.length === 0 ? undefined : { before: { blocks: before }, after: { blocks: after }, count: after.length }
}
