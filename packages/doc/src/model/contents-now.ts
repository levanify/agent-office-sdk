import { Schema } from 'effect'
import { child, childrenOf, element, everyElement, type Element } from '@office/ooxml'
import { leadsTo, linesAlone, linesIn, marksAround, paragraphsOf, type ContentsLines } from './contents-lines.ts'
import { emptyLine, entriesFor, marksOn, type Entry } from './contents.ts'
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

interface Line extends Entry {
  readonly marks: readonly string[]
}
interface Listing {
  readonly code: string
  readonly paragraphs: readonly Element[]
  readonly lines: readonly Line[]
}
export type Contents = readonly Listing[]
export function contentsNow(doc: DocReader): Contents {
  const all = doc.contentsFields,
    byCode = new Map(
      [...new Set(all.map((c) => c.code))].map((code) => [
        code,
        entriesFor(doc, readContentsCode(code)).map((e): Line => ({ ...e, marks: marksOn(doc.find(e.block)) })),
      ]),
    )
  return all.map((c) => ({ ...c, lines: byCode.get(c.code) ?? [] }))
}
function listedBefore(was: Contents, { code, paragraphs }: Listing): readonly Line[] | undefined {
  const own = new Set(paragraphs.map(idOf))
  return was.find((w) => w.code === code && w.paragraphs.some((p) => own.has(idOf(p))))?.lines
}

const sameLine = (a: Entry | undefined, b: Entry | undefined): boolean =>
  a !== undefined &&
  b !== undefined &&
  a.block === b.block &&
  a.level === b.level &&
  a.label === b.label &&
  a.text === b.text
const keepsMarks = (a: Line | undefined, b: Line): boolean =>
  a === undefined || a.marks.every((m) => b.marks.includes(m))
const sameLines = (a: readonly Line[], b: readonly Line[]): boolean =>
  a.length === b.length && b.every((l, i) => sameLine(a[i], l) && keepsMarks(a[i], l))
const wordsFor = ({ label, text }: Entry): string => (label === '' ? text : `${label}\t${text}`)
const pageIn = (p: Element): string => {
  const seat = fieldSeats(p).find((f) => fieldName(f.code) === 'PAGEREF')
  return seat === undefined ? '?' : saidBy(seat).trim()
}
const wordsOn = (doc: DocReader, p: Element): string =>
  doc
    .inline(p)
    .pieces.filter((x) => x.field === undefined || fieldName(x.field.code) !== 'PAGEREF')
    .map((x) => x.text)
    .join('')
    .replaceAll(/[^\S\t]+/g, ' ')
    .trim()
function homesOf(...all: readonly (readonly Line[])[]): ReadonlyMap<string, BlockId> {
  return new Map(all.flat().flatMap((l) => l.marks.map((m) => [m, l.block] as const)))
}
function oldLines(
  { lines }: ContentsLines,
  now: readonly Line[],
  was: readonly Line[] | undefined,
): ReadonlyMap<BlockId, Element> {
  const homes = homesOf(was ?? [], now),
    out = new Map<BlockId, Element>(),
    like = was ?? now
  for (const p of lines) {
    const to = leadsTo(p),
      block = to === undefined ? undefined : homes.get(to)
    if (block !== undefined && !out.has(block)) out.set(block, p)
  }
  return out.size > 0 || like.length !== lines.length
    ? out
    : new Map(
        like.flatMap((l, i) => {
          const p = lines[i]
          return p === undefined ? [] : [[l.block, p] as const]
        }),
      )
}

interface Marked {
  readonly name: string
  readonly change: readonly [before: Element, after: Element] | undefined
}
function markOn(doc: DocReader, block: BlockId, taken: ReadonlySet<string>): Marked | undefined {
  const p = doc.find(block),
    all = p === undefined ? [] : bookmarksOf(p),
    there = all.find(
      ([kind, number, name]) =>
        kind === 'start' && name.startsWith('_Toc') && all.some((m) => m[0] === 'end' && m[1] === number),
    )
  if (p === undefined || there !== undefined)
    return there === undefined ? undefined : { name: there[2], change: undefined }
  let name = `${ownMark}${sharedName(block)}`
  while (taken.has(name)) name += 'x'
  const { start, end } = bookmark(String((hashOf(name) % 0x3fffffff) + 1), name)
  return {
    name,
    change: [
      p,
      withMarks(p, [
        { range: { first: block, last: block, from: 0, to: doc.inline(p).text.length }, start: [start], end: [end] },
      ]),
    ],
  }
}
interface Writing {
  readonly doc: DocReader
  readonly shape: ContentsLines
  readonly links: boolean
  readonly pages: boolean
  readonly kinds: ReadonlyMap<Element, string>
  readonly width: number
}
const kindOf = ({ level, label }: Entry): string => `${level}${label === '' ? '' : ' numbered'}`
function settingsFor({ doc, shape, kinds, width }: Writing, entry: Entry, own: Element | undefined): Element {
  const like =
      own !== undefined && kinds.get(own) === kindOf(entry)
        ? own
        : shape.lines.find((p) => kinds.get(p) === kindOf(entry)),
    there = like === undefined ? undefined : child(like, 'w:pPr')
  if (there !== undefined) return there
  const { sheet } = doc.formatting,
    style = Array.from({ length: entry.level }, (_, i) => sheet.named(`toc ${entry.level - i}`, 'paragraph')).find(
      (s) => s !== undefined,
    ),
    start = 14 * (entry.level - 1)
  const right =
    shape.lines
      .flatMap((p) => childrenOf(child(child(p, 'w:pPr'), 'w:tabs'), 'w:tab'))
      .find((e) => e.attributes['w:val'] === 'right') ??
    element('w:tab', { 'w:val': 'right', 'w:leader': 'dot', 'w:pos': twips(width) })
  const tabs = element('w:tabs', {}, [
    ...(entry.label === ''
      ? []
      : [element('w:tab', { 'w:val': 'left', 'w:pos': twips(start + 14 + 8 * entry.level) })]),
    right,
  ])
  return element('w:pPr', {}, [
    ...(style === undefined ? [] : [setting('w:pStyle', style.id)]),
    tabs,
    ...(style === undefined ? [element('w:ind', { 'w:left': twips(start) })] : []),
  ])
}
function lineFor(writing: Writing, entry: Entry, own: Element | undefined, name: string, id: BlockId): Element {
  const { shape, links, pages } = writing,
    like = own ?? shape.lines.find((p) => [...everyElement(p)].some((e) => e.name === 'w:t')),
    run =
      like === undefined
        ? undefined
        : [...everyElement(like)].find((e) => e.name === 'w:r' && child(e, 'w:t') !== undefined),
    look = child(run, 'w:rPr')
  const words = [
    runOf(`${wordsFor(entry)}${pages ? '\t' : ''}`, look),
    ...(pages ? fieldRuns(`PAGEREF ${name} \\h`, own === undefined ? '?' : pageIn(own), look, true) : []),
  ]
  const { start, end } = marksAround(own)
  return withId(
    element('w:p', {}, [
      settingsFor(writing, entry, own),
      ...start,
      ...(links ? [element('w:hyperlink', { 'w:anchor': name, 'w:history': '1' }, words)] : words),
      ...end,
    ]),
    id,
  )
}

export interface SettledContents {
  readonly before: SettledBlocks
  readonly after: SettledBlocks
}
export function settledContents(doc: DocReader, was: Contents, now: Contents): SettledContents | undefined {
  const changed = now
    .map((c, nth) => ({ ...c, nth, had: listedBefore(was, c) }))
    .filter(({ had, lines }) => had === undefined || !sameLines(had, lines))
  if (changed.length === 0) return undefined
  const idFor = lineIds(doc)
  const names = new Set([...doc.paragraphs].flatMap((p) => (doc.holds(p).bookmarks ? marksOn(p) : []))),
    marked = new Map<BlockId, readonly [Element, Element]>(),
    before: Stretch[] = [],
    after: Stretch[] = []
  for (const { nth, code, paragraphs, lines, had } of changed) {
    const whole = linesIn(doc, paragraphs),
      shape = whole === undefined ? undefined : linesAlone(whole),
      first = paragraphs[0],
      at = first === undefined ? undefined : idOf(first)
    if (whole === undefined || shape === undefined || at === undefined) continue
    const home = whole.holder.name === 'w:sdtContent' ? (idOf(whole.holder) ?? String(nth)) : String(nth)
    const old = oldLines(shape, lines, had),
      known = new Map((had ?? []).map((l) => [l.block, l])),
      choice = readContentsCode(code)
    const stays = (l: Line): Element | undefined => {
      const p = old.get(l.block)
      return p !== undefined && (had === undefined ? wordsOn(doc, p) === wordsFor(l) : sameLine(known.get(l.block), l))
        ? p
        : undefined
    }
    const writing: Writing = {
      doc,
      shape,
      links: choice.links,
      pages: !fieldWords(code).includes('\\n'),
      kinds: new Map(
        [...old].flatMap(([block, p]) => {
          const had = known.get(block),
            now = lines.find((x) => x.block === block),
            l = had ?? (now === undefined ? undefined : { ...now, label: wordsOn(doc, p).includes('\t') ? '1' : '' })
          return l === undefined ? [] : [[p, kindOf(l)] as const]
        }),
      ),
      width: roomAt(doc, at).width,
    }
    const next = lines.map((l): Element => {
      const own = old.get(l.block),
        same = stays(l)
      if (same !== undefined && keepsMarks(known.get(l.block), l)) return same
      const mark = markOn(doc, l.block, names)
      if (mark?.change !== undefined && !marked.has(l.block)) marked.set(l.block, mark.change)
      if (same !== undefined && leadsTo(same) === mark?.name) return same
      return lineFor(
        writing,
        l,
        own,
        mark?.name ?? '',
        (own === undefined ? undefined : idOf(own)) ?? idFor(`${home} ${l.block}`),
      )
    })
    const none = shape.lines.find((p) => ![...old.values()].includes(p)),
      empty =
        none ??
        withId(emptyLine(doc.formatting.sheet.named('toc 1', 'paragraph')?.id, choice.caption), idFor(`${home} none`))
    const all = paragraphsOf(shape, withOthers(whole, shape, next.length === 0 ? [empty] : next))
    const [from, to] = changedPart(paragraphs, all),
      out = paragraphs.slice(from, paragraphs.length - to),
      into = all.slice(from, all.length - to)
    if (out.length === into.length && out.every((p, i) => sameTree(p, into[i]))) continue
    before.push({ gone: into.flatMap((p) => idOf(p) ?? []), xml: keptBlocks(out) })
    after.push({ gone: out.flatMap((p) => idOf(p) ?? []), xml: keptBlocks(into) })
  }
  if (after.length === 0 && marked.size === 0) return undefined
  const blocks = [...marked]
  return {
    before: {
      blocks: blocks.map(([block, [p]]) => ({ block, xml: keptXml(p) })),
      stretches: before.toReversed(),
      first: 'stretches',
    },
    after: { blocks: blocks.map(([block, [, p]]) => ({ block, xml: keptXml(p) })), stretches: after },
  }
}
function withOthers(whole: ContentsLines, { lines }: ContentsLines, next: readonly Element[]): readonly Element[] {
  const out = [...next],
    own = new Set(lines)
  let after: Element | undefined
  for (const p of whole.lines) {
    const at = out.findIndex((x) => idOf(x) === idOf(p))
    if (own.has(p)) {
      if (at >= 0) after = out[at]
      continue
    }
    out.splice(after === undefined ? 0 : out.indexOf(after) + 1, 0, p)
    after = p
  }
  return out
}
function changedPart(a: readonly Element[], b: readonly Element[]): readonly [from: number, to: number] {
  const most = Math.min(a.length, b.length) - 1
  let from = 0,
    to = 0
  while (from < most && sameTree(a[from], b[from])) from++
  while (from + to < most && sameTree(a[a.length - 1 - to], b[b.length - 1 - to])) to++
  return [from, to]
}
function lineIds(doc: DocReader): (of: string) => BlockId {
  const given = new Set<BlockId>(),
    named = (name: string): BlockId => Schema.decodeUnknownSync(BlockId)(`k_${sharedName(name)}`)
  return (of) => {
    let name = `contents ${of}`
    while (doc.find(named(name)) !== undefined || given.has(named(name))) name += ' again'
    given.add(named(name))
    return named(name)
  }
}
