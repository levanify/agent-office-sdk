import { child, element, everyElement, type Element } from '@office/ooxml'
import { contentsThere, linesIn, paragraphsOf, type ContentsLines } from './contents-lines.ts'
import { entriesFor, type Entry } from './contents.ts'
import type { DocReader } from './doc.ts'
import { fieldRuns, fieldSeats, saidBy } from './field-results.ts'
import { readContentsCode } from './fields.ts'
import { BlockId, hashOf, sharedName } from './ids.ts'
import { fieldName, fieldWords } from './inline.ts'
import { bookmark, withMarks } from './marks.ts'
import { bookmarksOf, type SettledBlocks, type SettledStretch as Stretch } from './reference-numbers.ts'
import { roomAt } from './measures.ts'
import { keptBlocks, keptXml, ownMark } from './steps.ts'
import { runOf } from './text-changes.ts'
import { idOf, sameTree, setting, twips, withId } from './tree.ts'

interface Line extends Entry { readonly marks: readonly string[] }
export type Contents = ReadonlyMap<string, readonly Line[]>
const marksOn = (p: Element | undefined): readonly string[] => (p === undefined ? [] : bookmarksOf(p).flatMap(([kind, , name]) => (kind === 'start' ? [name] : [])))
export const contentsNow = (doc: DocReader): Contents => new Map(contentsThere(doc).map(({ code }) => [code, entriesFor(doc, readContentsCode(code)).map((e) => ({ ...e, marks: marksOn(doc.find(e.block)) }))]))

const sameLine = (a: Entry | undefined, b: Entry | undefined): boolean => a !== undefined && b !== undefined && a.block === b.block && a.level === b.level && a.label === b.label && a.text === b.text
const sameLines = (a: readonly Entry[], b: readonly Entry[]): boolean => a.length === b.length && a.every((l, i) => sameLine(l, b[i]))
const wordsFor = ({ label, text }: Entry): string => (label === '' ? text : `${label}\t${text}`)
const pageIn = (p: Element): string => { const seat = fieldSeats(p).find((f) => fieldName(f.code) === 'PAGEREF'); return seat === undefined ? '?' : saidBy(seat).trim() }
const leadsTo = (p: Element): string | undefined => { const seat = fieldSeats(p).find((f) => fieldName(f.code) === 'PAGEREF'); return (seat === undefined ? undefined : fieldWords(seat.code)[1]) ?? [...everyElement(p)].find((e) => e.name === 'w:hyperlink')?.attributes['w:anchor'] }
const wordsOn = (doc: DocReader, p: Element): string => doc.inline(p).pieces.filter((x) => x.field === undefined || fieldName(x.field.code) !== 'PAGEREF').map((x) => x.text).join('').replaceAll(/[^\S\t]+/g, ' ').trim()
function homesOf(...all: readonly (readonly Line[])[]): ReadonlyMap<string, BlockId> { return new Map(all.flat().flatMap((l) => l.marks.map((m) => [m, l.block] as const))) }
function oldLines({ lines }: ContentsLines, now: readonly Line[], was: readonly Line[] | undefined): ReadonlyMap<BlockId, Element> {
  const homes = homesOf(was ?? [], now), out = new Map<BlockId, Element>(), like = was ?? now
  for (const p of lines) { const to = leadsTo(p), block = to === undefined ? undefined : homes.get(to); if (block !== undefined && !out.has(block)) out.set(block, p) }
  return out.size > 0 || like.length !== lines.length ? out : new Map(like.flatMap((l, i) => { const p = lines[i]; return p === undefined ? [] : [[l.block, p] as const] }))
}

interface Marked { readonly name: string; readonly change: readonly [before: Element, after: Element] | undefined }
function markOn(doc: DocReader, block: BlockId, taken: ReadonlySet<string>): Marked | undefined {
  const p = doc.find(block), all = p === undefined ? [] : bookmarksOf(p), there = all.find(([kind, number, name]) => kind === 'start' && name.startsWith('_Toc') && all.some((m) => m[0] === 'end' && m[1] === number))
  if (p === undefined || there !== undefined) return there === undefined ? undefined : { name: there[2], change: undefined }
  let name = `${ownMark}${sharedName(block)}`
  while (taken.has(name)) name += 'x'
  const { start, end } = bookmark(String((hashOf(name) % 0x3fffffff) + 1), name)
  return { name, change: [p, withMarks(p, [{ range: { first: block, last: block, from: 0, to: doc.inline(p).text.length }, start: [start], end: [end] }])] }
}
interface Writing { readonly doc: DocReader; readonly shape: ContentsLines; readonly links: boolean; readonly pages: boolean; readonly kinds: ReadonlyMap<Element, string>; readonly width: number }
const kindOf = ({ level, label }: Entry): string => `${level}${label === '' ? '' : ' numbered'}`
function settingsFor({ doc, shape, kinds, width }: Writing, entry: Entry, own: Element | undefined): Element {
  const like = own !== undefined && kinds.get(own) === kindOf(entry) ? own : shape.lines.find((p) => kinds.get(p) === kindOf(entry)), there = like === undefined ? undefined : child(like, 'w:pPr')
  if (there !== undefined) return there
  const { sheet } = doc.formatting, style = Array.from({ length: entry.level }, (_, i) => sheet.named(`toc ${entry.level - i}`, 'paragraph')).find((s) => s !== undefined), start = 14 * (entry.level - 1)
  const tabs = element('w:tabs', {}, [...(entry.label === '' ? [] : [element('w:tab', { 'w:val': 'left', 'w:pos': twips(start + 14 + 8 * entry.level) })]), element('w:tab', { 'w:val': 'right', 'w:leader': 'dot', 'w:pos': twips(width) })])
  return element('w:pPr', {}, [...(style === undefined ? [] : [setting('w:pStyle', style.id)]), tabs, ...(style === undefined ? [element('w:ind', { 'w:left': twips(start) })] : [])])
}
function lineFor(writing: Writing, entry: Entry, own: Element | undefined, name: string, id: BlockId): Element {
  const { shape, links, pages } = writing, like = own ?? shape.lines.find((p) => [...everyElement(p)].some((e) => e.name === 'w:t')), run = like === undefined ? undefined : [...everyElement(like)].find((e) => e.name === 'w:r' && child(e, 'w:t') !== undefined), look = child(run, 'w:rPr')
  const words = [runOf(`${wordsFor(entry)}${pages ? '\t' : ''}`, look), ...(pages ? fieldRuns(`PAGEREF ${name} \\h`, own === undefined ? '?' : pageIn(own), look, true) : [])]
  return withId(element('w:p', {}, [settingsFor(writing, entry, own), ...(links ? [element('w:hyperlink', { 'w:anchor': name, 'w:history': '1' }, words)] : words)]), id)
}

export interface SettledContents { readonly before: SettledBlocks; readonly after: SettledBlocks }
export function settledContents(doc: DocReader, was: Contents, now: Contents): SettledContents | undefined {
  if ([...now].every(([code, lines]) => { const had = was.get(code); return had !== undefined && sameLines(had, lines) })) return undefined
  const names = new Set([...doc.paragraphs].flatMap((p) => (doc.holds(p).bookmarks ? marksOn(p) : []))), marked = new Map<BlockId, readonly [Element, Element]>(), before: Stretch[] = [], after: Stretch[] = []
  for (const [nth, { code, paragraphs }] of contentsThere(doc).entries()) {
    const lines = now.get(code) ?? [], had = was.get(code), shape = linesIn(doc, paragraphs), first = paragraphs[0], at = first === undefined ? undefined : idOf(first)
    if (shape === undefined || at === undefined || (had !== undefined && sameLines(had, lines))) continue
    const old = oldLines(shape, lines, had), known = new Map((had ?? []).map((l) => [l.block, l])), choice = readContentsCode(code)
    const stays = (l: Line): Element | undefined => { const p = old.get(l.block); return p !== undefined && (had === undefined ? wordsOn(doc, p) === wordsFor(l) : sameLine(known.get(l.block), l)) ? p : undefined }
    const writing: Writing = { doc, shape, links: choice.links, pages: !fieldWords(code).includes('\\n'), kinds: new Map([...old].flatMap(([block, p]) => { const l = known.get(block) ?? lines.find((x) => x.block === block); return l === undefined ? [] : [[p, kindOf(l)] as const] })), width: roomAt(doc, at).width }
    const next = lines.map((l): Element => {
      const own = old.get(l.block), same = stays(l)
      if (same !== undefined) return same
      const mark = markOn(doc, l.block, names)
      if (mark?.change !== undefined && !marked.has(l.block)) marked.set(l.block, mark.change)
      return lineFor(writing, l, own, mark?.name ?? '', (own === undefined ? undefined : idOf(own)) ?? idFor(doc, `${nth} ${l.block}`))
    })
    const none = shape.lines.find((p) => ![...old.values()].includes(p)), empty = none ?? withId(element('w:p', {}, [settingsFor(writing, { block: at, level: 1, label: '', text: '' }, undefined), runOf('There are no headings yet', undefined)]), idFor(doc, `${nth} none`))
    const all = paragraphsOf(shape, next.length === 0 ? [empty] : next)
    const [from, to] = changedPart(paragraphs, all), out = paragraphs.slice(from, paragraphs.length - to), into = all.slice(from, all.length - to)
    if (out.length === into.length && out.every((p, i) => sameTree(p, into[i]))) continue
    before.push({ gone: into.flatMap((p) => idOf(p) ?? []), xml: keptBlocks(out) })
    after.push({ gone: out.flatMap((p) => idOf(p) ?? []), xml: keptBlocks(into) })
  }
  if (after.length === 0) return undefined
  const blocks = [...marked]
  return { before: { blocks: blocks.map(([block, [p]]) => ({ block, xml: keptXml(p) })), stretches: before.toReversed(), first: 'stretches' }, after: { blocks: blocks.map(([block, [, p]]) => ({ block, xml: keptXml(p) })), stretches: after } }
}
function changedPart(a: readonly Element[], b: readonly Element[]): readonly [from: number, to: number] {
  const most = Math.min(a.length, b.length) - 1
  let from = 0, to = 0
  while (from < most && sameTree(a[from], b[from])) from++
  while (from + to < most && sameTree(a[a.length - 1 - to], b[b.length - 1 - to])) to++
  return [from, to]
}
function idFor(doc: DocReader, of: string): BlockId {
  let name = `contents ${of}`
  while (doc.find(BlockId.parse(`k_${sharedName(name)}`)) !== undefined) name += ' again'
  return BlockId.parse(`k_${sharedName(name)}`)
}
