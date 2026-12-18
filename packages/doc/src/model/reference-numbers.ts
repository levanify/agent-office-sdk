import { KeptXml, listOf, record } from '@office/core'
import { child, elementsOf, type Element } from '@office/ooxml'
import { z } from 'zod'
import type { DocReader } from './doc.ts'
import { fieldSeats, withResults } from './field-results.ts'
import { paragraphsIn } from './flow.ts'
import { BlockId, markOf } from './ids.ts'
import { fieldName, fieldWords, wrappers } from './inline.ts'
import { changeRuns } from './inline-tree.ts'
import { numberText } from './number-text.ts'
import { shownToAll } from './shown-to-all.ts'
import { keptXml } from './steps.ts'
import { idOf, valueOf, wholeOf } from './tree.ts'

export const SettledBlocks = record({ blocks: listOf(record({ block: BlockId, xml: KeptXml })), shown: z.literal('to all').optional() })
export type SettledBlocks = z.infer<typeof SettledBlocks>
export const lostReference = 'Error! Reference source not found.'
const formats: ReadonlyMap<string, string> = new Map([['ARABIC', 'decimal'], ['ROMAN', 'upperRoman'], ['roman', 'lowerRoman'], ['ALPHABETIC', 'upperLetter'], ['alphabetic', 'lowerLetter']])
const known: ReadonlySet<string> = new Set(['\\*', '\\f', '\\h', '\\r', '\\c', '\\n', '\\s', '\\w', '\\t'])

interface Bookmark { readonly paragraph: Element; readonly from: number; readonly to: number | undefined; readonly number: string }
export type Numbers = ReadonlyMap<string, string>
interface Place { readonly id: BlockId; readonly start: Element; readonly code: string; readonly nth: number }

export function bookmarksOf(p: Element): readonly (readonly [kind: 'start' | 'end', id: string, name: string, at: number])[] {
  const out: (readonly ['start' | 'end', string, string, number])[] = []
  let reading = { at: 0, fields: 1 }
  const walk = (parent: Element): void => {
    for (const c of elementsOf(parent)) {
      if (c.name === 'w:bookmarkStart') out.push(['start', c.attributes['w:id'] ?? '', c.attributes['w:name'] ?? '', reading.at])
      else if (c.name === 'w:bookmarkEnd') out.push(['end', c.attributes['w:id'] ?? '', '', reading.at])
      else if (wrappers.has(c.name) && c.name !== 'w:del' && c.name !== 'w:moveFrom') walk(c)
      else reading = changeRuns({ name: 'x', attributes: {}, children: [c] }, (r) => [r], reading).end
    }
  }
  walk(p)
  return out
}
const switchAfter = (words: readonly string[], name: string): string | undefined => { const at = words.indexOf(name); return at < 0 ? undefined : words[at + 1] }

export function referenceNumbers(doc: DocReader): Numbers {
  const places: Place[] = [], paragraphs = [...paragraphsIn(doc.body.blocks)], counts = new Map<string, number>(), starts = new Map<string, readonly [Element, number]>(), names = new Map<string, string>()
  const out = new Map<string, string>(), bookmarks = new Map<string, Bookmark>()
  for (const p of paragraphs) {
    const id = idOf(p)
    if (id === undefined) continue
    if (doc.holds(p).bookmarks) for (const [kind, number, name, at] of bookmarksOf(p)) {
      if (kind === 'start') { starts.set(number, [p, at]); names.set(number, name); bookmarks.set(name, { paragraph: p, from: at, to: undefined, number: doc.label(id)?.text ?? '' }) } else {
        const start = starts.get(number), name = names.get(number)
        const known = name === undefined ? undefined : bookmarks.get(name)
        if (start?.[0] === p && known !== undefined && name !== undefined) bookmarks.set(name, { ...known, to: at })
      }
    }
    if (!doc.holds(p).fields) continue
    fieldSeats(p).forEach((f, nth) => places.push({ id, start: f.start, code: f.code, nth }))
  }
  if (places.length === 0) return out
  const heading = new Map<string, number>(), level = (id: string): number | undefined => heading.get(id)
  if (places.some((x) => x.code.includes('\\s'))) for (const p of paragraphs) { const id = idOf(p), at = doc.formatting.paragraph(p).outline; if (id !== undefined && at !== undefined) heading.set(id, at + 1) }
  const order = new Map(paragraphs.map((p, i) => [idOf(p) ?? '', i])), since = new Map<string, number>()
  const results = new Map<Element, string>()
  for (const x of places) {
    const words = fieldWords(x.code), name = fieldName(x.code), series = words[1] ?? ''
    if (name !== 'SEQ' || words.some((w) => w.startsWith('\\') && !known.has(w))) continue
    const at = order.get(x.id) ?? 0, reset = wholeOf(switchAfter(words, '\\s')), from = since.get(series) ?? 0
    if (reset !== undefined && paragraphs.slice(from, at + 1).some((p) => (level(idOf(p) ?? '') ?? 99) <= reset)) counts.set(series, 0)
    since.set(series, at)
    const fixed = wholeOf(switchAfter(words, '\\r')), now = fixed ?? (words.includes('\\c') ? counts.get(series) ?? 0 : (counts.get(series) ?? 0) + 1)
    counts.set(series, now)
    const shown = words.includes('\\h') ? '' : numberText(now, formats.get(switchAfter(words, '\\*') ?? 'ARABIC') ?? 'decimal')
    results.set(x.start, shown)
    out.set(`${x.id} ${x.nth}`, shown)
  }
  const notes = places.some((x) => fieldName(x.code) === 'NOTEREF') ? noteNumbers(doc) : undefined
  for (const x of places) {
    const words = fieldWords(x.code), name = fieldName(x.code)
    if (name === 'NOTEREF' && notes !== undefined) {
      const bookmark = bookmarks.get(words[1] ?? ''), piece = bookmark === undefined ? undefined : doc.inline(bookmark.paragraph).pieces.find((n) => n.kind === 'note' && n.from >= bookmark.from && n.to <= (bookmark.to ?? n.to)), shown = piece === undefined ? undefined : notes.get(piece.node)
      out.set(`${x.id} ${x.nth}`, shown ?? lostReference)
    }
    if (name !== 'REF' || words.some((w) => w.startsWith('\\') && !known.has(w))) continue
    const bookmark = bookmarks.get(words[1] ?? '')
    if (bookmark === undefined) { out.set(`${x.id} ${x.nth}`, lostReference); continue }
    const byNumber = words.some((w) => w === '\\r' || w === '\\n' || w === '\\w')
    out.set(`${x.id} ${x.nth}`, byNumber ? (bookmark.number === '' ? '0' : bookmark.number.replace(/\.$/, '')) : textBetween(doc, bookmark, results))
  }
  return out
}
function noteNumbers(doc: DocReader): ReadonlyMap<Element, string> | undefined {
  const path = doc.related('settings'), own = child(path === undefined ? undefined : doc.tree(path), 'w:footnotePr'), restarts = valueOf(own, 'w:numRestart') ?? 'continuous', format = valueOf(own, 'w:numFmt') ?? 'decimal', start = wholeOf(valueOf(own, 'w:numStart')) ?? 1
  if (restarts !== 'continuous' || doc.sections.some((s) => child(s.properties, 'w:footnotePr') !== undefined)) return undefined
  const out = new Map<Element, string>()
  for (const p of paragraphsIn(doc.body.blocks)) for (const x of doc.inline(p).pieces) if (x.kind === 'note' && x.node.name === 'w:footnoteReference' && x.node.attributes['w:customMarkFollows'] === undefined) out.set(x.node, numberText(start + out.size, format))
  return out
}
function textBetween(doc: DocReader, { paragraph, from, to }: Bookmark, results: ReadonlyMap<Element, string>): string {
  const before = doc.inline(paragraph).text, seats = fieldSeats(paragraph).filter((f) => results.has(f.start))
  if (seats.length === 0) return before.slice(from, to).replaceAll('\uFFFC', '')
  const next = withResults(paragraph, results), after = doc.inline(next).text, shift = after.length - before.length
  const marks = bookmarksOf(next), name = marks.find((m) => m[0] === 'start' && m[3] === from), end = name === undefined ? undefined : marks.find((m) => m[0] === 'end' && m[1] === name[1])
  return after.slice(from, end?.[3] ?? (to === undefined ? undefined : to + shift)).replaceAll('\uFFFC', '')
}
const isShown = (doc: DocReader, block: BlockId, xml: KeptXml): boolean => shownToAll(doc, [{ kind: 'instead', of: block, was: markOf(''), xml }])
export interface SettledNumbers { readonly before: SettledBlocks; readonly after: SettledBlocks; readonly count: number }
export function settledNumbers(doc: DocReader, was: Numbers, now: Numbers): SettledNumbers | undefined {
  const byBlock = new Map<BlockId, Map<number, string>>()
  for (const [key, shown] of now) {
    if (was.get(key) === shown) continue
    const [block = '', nth = ''] = key.split(' '), id = BlockId.parse(block), mine = byBlock.get(id) ?? new Map<number, string>()
    byBlock.set(id, mine.set(Number(nth), shown))
  }
  const before: SettledBlocks['blocks'][number][] = [], after: SettledBlocks['blocks'][number][] = []
  for (const [block, texts] of byBlock) {
    const p = doc.find(block), seats = p === undefined ? [] : fieldSeats(p), next = p === undefined ? undefined : withResults(p, new Map(seats.flatMap((f, nth) => { const shown = texts.get(nth); return shown === undefined ? [] : [[f.start, shown] as const] })))
    if (p === undefined || next === undefined || doc.inline(p).text === doc.inline(next).text) continue
    before.push({ block, xml: keptXml(p) })
    after.push({ block, xml: keptXml(next) })
  }
  return after.length === 0 ? undefined : { before: { blocks: before }, after: { blocks: after, ...(after.every(({ block, xml }) => isShown(doc, block, xml)) ? { shown: 'to all' } : {}) }, count: after.length }
}
