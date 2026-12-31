import { Schema } from 'effect'
import { UserText } from '@office/core'
import { elementsOf, everyElement, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { flowing, paragraphsIn, rowsOf } from './flow.ts'
import { headingsOf } from './headings.ts'
import { markOf, readBlockId, textOffset, TextMark, type BlockId, type TextOffset } from './ids.ts'
import { cellNamed, columnLetters, seatOfCell } from './table-grid.ts'
import { chartIn, idOf } from './tree.ts'
import { isSeparator } from './what-is-drawn.ts'

export interface TextPart {
  readonly from: TextOffset
  readonly to: TextOffset
  readonly was: TextMark
}
export interface Spot {
  readonly block: BlockId
  readonly words?: TextPart
  readonly drawing?: string
  readonly inside?: string
}

export function writeSpot(spot: Spot): UserText {
  const { block, words, drawing, inside } = spot
  return Schema.decodeUnknownSync(UserText)(
    words !== undefined
      ? `${block}:${words.from}-${words.to}:${words.was}`
      : drawing !== undefined
        ? `${block}/d${drawing}`
        : inside !== undefined
          ? `${block}/${inside}`
          : block,
  )
}
export function readSpot(anchor: string): Spot | undefined {
  const found = /^(k_[0-9A-Za-z]+)(?::(\d+)-(\d+):([\w-]+)|\/d([^/]+)|\/([^/]+))?$/.exec(anchor),
    block = readBlockId(found?.[1])
  if (found === null || block === undefined) return undefined
  const [, , from, to, was, drawing, inside] = found
  if (from !== undefined && to !== undefined && was !== undefined)
    return {
      block,
      words: {
        from: textOffset(Number(from)),
        to: textOffset(Number(to)),
        was: Schema.decodeUnknownSync(TextMark)(was),
      },
    }
  return drawing !== undefined ? { block, drawing } : inside !== undefined ? { block, inside } : { block }
}

const plain = (text: string): string => text.trim().toLowerCase().replaceAll(/\s+/g, ' ')
export const textOfBlock = (doc: DocReader, e: Element): string =>
  e.name === 'w:p' ? doc.inline(e).text : [...paragraphsIn([e])].map((p) => doc.inline(p).text).join('\n')

export interface Picture {
  readonly block: BlockId
  readonly drawing: Element
  readonly number: string
  readonly chart: boolean
}
export function picturesOf(doc: DocReader): readonly Picture[] {
  const out: Picture[] = []
  for (const p of doc.paragraphs) {
    const block = doc.holds(p).objects ? idOf(p) : undefined
    if (block !== undefined) out.push(...picturesIn(doc, p, block))
  }
  return out
}
export function picturesIn(doc: DocReader, p: Element, block: BlockId): readonly Picture[] {
  return doc.inline(p).pieces.flatMap((piece) => {
    if (piece.kind !== 'object') return []
    const all = [...everyElement(piece.node)],
      drawing = all.find((e) => e.name === 'w:drawing'),
      number = all.find((e) => e.name === 'wp:docPr')?.attributes['id']
    return drawing === undefined || number === undefined
      ? []
      : [{ block, drawing, number, chart: chartIn(drawing) !== undefined }]
  })
}

const inSeparator = (doc: DocReader, id: BlockId): boolean => {
  const [note] = doc.storyOf(id)?.pathTo(id) ?? []
  return note !== undefined && (note.name === 'w:footnote' || note.name === 'w:endnote') && isSeparator(note)
}
export function locate(doc: DocReader, address: string): Spot | undefined {
  const text = address.trim(),
    direct = readSpot(text)
  if (direct !== undefined)
    return doc.find(direct.block) === undefined || inSeparator(doc, direct.block) ? undefined : direct
  const quoted = /^([^"“]+)["“](.+)["”]$/s.exec(text)
  if (quoted !== null) {
    const outer = locate(doc, quoted[1] ?? ''),
      words = quoted[2] ?? '',
      p = outer === undefined ? undefined : doc.find(outer.block)
    if (outer !== undefined && p?.name === 'w:p') {
      const has = doc.inline(p).text,
        at = has.indexOf(words)
      return at < 0 || has.includes(words, at + 1)
        ? undefined
        : { block: outer.block, words: { from: textOffset(at), to: textOffset(at + words.length), was: markOf(has) } }
    }
  }
  const link = /^(.+)\/\s*link\s+(\d+)$/is.exec(text)
  if (link !== null) {
    const outer = locate(doc, link[1] ?? ''),
      holder = outer === undefined ? undefined : doc.find(outer.block),
      inside = holder === undefined ? undefined : linksIn(holder)[Number(link[2]) - 1],
      at = inside === undefined ? undefined : controlled(doc, inside, outer?.block)
    return at === undefined || inside === undefined ? undefined : { block: at.id, inside }
  }
  const counted = /^(paragraph|table|section|picture|chart|footnote|endnote)\s+(\d+)(.*)$/is.exec(text)
  if (counted !== null)
    return numbered(doc, (counted[1] ?? '').toLowerCase(), Number(counted[2]), (counted[3] ?? '').trim())
  const heading = underHeading(doc, text)
  return heading
}
function numbered(doc: DocReader, kind: string, n: number, rest: string): Spot | undefined {
  if (kind === 'section') {
    const s = doc.sections[n - 1]
    return s === undefined || rest !== '' ? undefined : { block: s.id }
  }
  if (kind === 'picture' || kind === 'chart') {
    const found = picturesOf(doc).filter((x) => x.chart === (kind === 'chart'))[n - 1]
    return found === undefined || rest !== '' ? undefined : { block: found.block, drawing: found.number }
  }
  if (kind === 'footnote' || kind === 'endnote') {
    const id = (kind === 'footnote' ? footnotesIn(doc) : endnotesIn(doc))[n - 1]
    return id === undefined || rest !== '' ? undefined : { block: id }
  }
  const block = doc.blocks.find((b) => b.kind === kind && b.number === n)
  return block === undefined
    ? undefined
    : rest === ''
      ? { block: block.id }
      : block.kind === 'table'
        ? inTable(block.element, rest)
        : undefined
}
const tablesIn = (cell: Element): readonly Element[] => [...flowing(elementsOf(cell))].filter((e) => e.name === 'w:tbl')
function inTable(table: Element, rest: string): Spot | undefined {
  const nested = /^[!,/]?\s*([A-Z]+)(\d+)\s+table\s+(\d+)(.*)$/is.exec(rest)
  if (nested !== null) {
    const host = cellNamed(table, nested[1] ?? '', Number(nested[2])),
      inner = host === undefined ? undefined : tablesIn(host)[Number(nested[3]) - 1],
      tail = (nested[4] ?? '').trim()
    if (inner === undefined) return undefined
    if (tail !== '') return inTable(inner, tail)
    const id = idOf(inner)
    return id === undefined ? undefined : { block: id }
  }
  const row = /^row\s+(\d+)$/i.exec(rest),
    cell = /^[!,/]?\s*([A-Z]+)(\d+)(?:\s+paragraph\s+(\d+))?$/i.exec(rest)
  const found =
    row !== null
      ? rowsOf(table)[Number(row[1]) - 1]
      : cell === null
        ? undefined
        : cellNamed(table, (cell[1] ?? '').toUpperCase(), Number(cell[2]))
  const inside =
      found === undefined || cell?.[3] === undefined
        ? found
        : [...paragraphsIn(elementsOf(found))][Number(cell[3]) - 1],
    id = inside === undefined ? undefined : idOf(inside)
  return id === undefined ? undefined : { block: id }
}
export const footnotesIn = (doc: DocReader): readonly BlockId[] => doc.footnotes
export const readFootnotes = (doc: DocReader): readonly BlockId[] => orderedNotes(doc, 'footnote')
export const endnotesIn = (doc: DocReader): readonly BlockId[] => orderedNotes(doc, 'endnote')
function orderedNotes(doc: DocReader, kind: 'footnote' | 'endnote'): readonly BlockId[] {
  const path = doc.related(kind === 'footnote' ? 'footnotes' : 'endnotes'),
    notes = path === undefined ? [] : (doc.story(path)?.blocks ?? []),
    byNumber = new Map(notes.toReversed().map((x) => [x.attributes['w:id'], x]))
  return [...doc.paragraphs]
    .flatMap((p) => doc.inline(p).pieces)
    .flatMap((piece) => {
      const number =
          piece.kind === 'note' && piece.node.name === 'w:' + kind + 'Reference'
            ? piece.node.attributes['w:id']
            : undefined,
        note = number === undefined ? undefined : byNumber.get(number)
      const id = note === undefined ? undefined : idOf(note)
      return id === undefined ? [] : [id]
    })
}
function underHeading(doc: DocReader, text: string): Spot | undefined {
  const inner = /^(.*)[,>]\s*(paragraph|table)\s+(\d+)$/is.exec(text),
    path = (inner?.[1] ?? text)
      .split('>')
      .map(plain)
      .filter((p) => p !== '')
  const found = headingsOf(doc).filter((h) => {
    const whole = [...h.above, h.text].map(plain)
    return (
      path.length > 0 &&
      path.length <= whole.length &&
      path.every((p, i) => p === whole[whole.length - path.length + i])
    )
  })
  const exact =
    found.length === 1
      ? found[0]
      : found.find(
          (h) =>
            h.above.length + 1 === path.length && found.filter((x) => x.above.length === h.above.length).length === 1,
        )
  if (exact === undefined) return undefined
  if (inner === null) return { block: exact.block }
  const at = doc.blockAt(exact.block) ?? 0,
    next = headingsOf(doc).find((h) => h.level <= exact.level && (doc.blockAt(h.block) ?? 0) > at),
    end = next === undefined ? doc.blocks.length : (doc.blockAt(next.block) ?? doc.blocks.length)
  const block = doc.blocks.slice(at + 1, end).filter((b) => b.kind === inner[2]?.toLowerCase())[Number(inner[3]) - 1]
  return block === undefined ? undefined : { block: block.id }
}

export function anchorFor(doc: DocReader, address: string): UserText | undefined {
  const spot = locate(doc, address)
  return spot === undefined ? undefined : writeSpot(spot)
}
const linksIn = (e: Element): readonly string[] =>
  [...everyElement(e)].flatMap((x) =>
    x.name === 'w:tag' && x.attributes['w:val']?.startsWith('office:l_') === true
      ? [x.attributes['w:val'].slice(7)]
      : [],
  )
const holdsTag = (e: Element, link: string): boolean => linksIn(e).includes(link)
export interface Controlled {
  readonly id: BlockId
  readonly paragraph: Element
}
export function controlled(doc: DocReader, link: string, near?: BlockId): Controlled | undefined {
  const here = near === undefined ? undefined : doc.find(near)
  if (near !== undefined && here !== undefined && here.name === 'w:p' && holdsTag(here, link))
    return { id: near, paragraph: here }
  for (const story of doc.stories)
    for (const p of paragraphsIn(
      story.blocks.flatMap((b) => (b.name === 'w:footnote' || b.name === 'w:endnote' ? elementsOf(b) : [b])),
    )) {
      const id = idOf(p)
      if (id !== undefined && holdsTag(p, link)) return { id, paragraph: p }
    }
  return undefined
}
export function betweenMarks(
  doc: DocReader,
  paragraph: Element,
  number: string,
): { readonly from: number; readonly to: number } | undefined {
  const all = [...everyElement(paragraph)],
    at = (name: string): number => all.findIndex((x) => x.name === name && x.attributes['w:id'] === number),
    from = at('w:commentRangeStart'),
    to = at('w:commentRangeEnd')
  if (from < 0 || to < from) return undefined
  const runs = new Set(all.slice(from, to))
  const pieces = doc
    .inline(paragraph)
    .pieces.filter((x) => x.deleted === undefined && x.run !== undefined && runs.has(x.run))
  const first = pieces[0],
    last = pieces.at(-1)
  return first === undefined || last === undefined ? undefined : { from: first.from, to: last.to }
}
const withWords = (where: string, has: string, said: string): string =>
  said === '' || has.indexOf(said) !== has.lastIndexOf(said) ? where : `${where} "${said}"`
export function addressOf(doc: DocReader, anchor: UserText, original = false): string | undefined {
  const nested = anchor.includes('/') ? readBlockId(anchor.slice(anchor.lastIndexOf('/') + 1)) : undefined
  const spot: Spot | undefined =
      nested !== undefined && String(doc.placeOf(nested)) === anchor ? { block: nested } : readSpot(anchor),
    e = spot === undefined ? undefined : doc.find(spot.block)
  if (spot?.inside?.startsWith('l_') === true && (e === undefined || !holdsTag(e, spot.inside))) {
    const moved = controlled(doc, spot.inside)
    return moved === undefined
      ? undefined
      : `${describe(doc, moved.id, moved.paragraph, !original)}/link ${linksIn(moved.paragraph).indexOf(spot.inside) + 1}`
  }
  if (spot === undefined || e === undefined) return undefined
  const where = describe(doc, spot.block, e, !original)
  if (spot.drawing !== undefined) {
    const all = picturesOf(doc),
      mine = all.find((p) => p.block === spot.block && p.number === spot.drawing)
    return mine === undefined
      ? undefined
      : `${mine.chart ? 'chart' : 'picture'} ${all.filter((p) => p.chart === mine.chart).indexOf(mine) + 1}`
  }
  if (spot.inside?.startsWith('l_') === true) return `${where}/link ${linksIn(e).indexOf(spot.inside) + 1}`
  const comment = /^c(-?\d+)$/.exec(spot.inside ?? '')?.[1]
  if (comment !== undefined) {
    const range = e.name === 'w:p' ? betweenMarks(doc, e, comment) : undefined,
      all = doc.inline(e).text,
      said = range === undefined ? '' : all.slice(range.from, range.to)
    return said === all ? where : withWords(where, all, said)
  }
  if (spot.inside !== undefined)
    return [...everyElement(e)].some((x) => x.attributes['w:val'] === `office:${spot.inside}`) ? where : undefined
  const words = spot.words,
    has = words === undefined || e.name !== 'w:p' ? undefined : doc.inline(e).text
  if (words === undefined || has === undefined || markOf(has) !== words.was) return where
  return withWords(where, has, has.slice(words.from, words.to))
}
export function describe(doc: DocReader, id: BlockId, e: Element, nested = false): string {
  const at = doc.blockAt(id),
    top = at === undefined ? undefined : doc.blocks[at]
  if (top !== undefined) return `${top.kind} ${top.number}`
  const story = doc.storyOf(id)
  if (nested && story?.container.name === 'w:endnotes') {
    const ordered = endnotesIn(doc),
      parent = story
        .pathTo(id)
        .map(idOf)
        .find((x) => x !== undefined && ordered.includes(x)),
      index = ordered.indexOf(parent ?? id)
    if (index >= 0) return 'endnote ' + (index + 1)
  }
  const note = footnotesIn(doc).indexOf(id)
  if (note >= 0) return `footnote ${note + 1}`
  const holder = (doc.storyOf(id)?.pathTo(id) ?? [])
    .map(idOf)
    .find((x) => x !== undefined && x !== id && footnotesIn(doc).includes(x))
  if (holder !== undefined) return `footnote ${footnotesIn(doc).indexOf(holder) + 1}`
  const section = doc.sections.find((s) => s.id === id)
  if (section !== undefined) return `section ${section.number}`
  const path = doc.storyOf(id)?.pathTo(id) ?? [],
    tableAt = path.findLastIndex((x) => x.name === 'w:tbl' && doc.blockAt(idOf(x) ?? id) !== undefined),
    table = path[tableAt],
    tableId = table === undefined ? undefined : idOf(table)
  if (table === undefined || tableId === undefined) return id
  let name = describe(doc, tableId, table),
    grid = table,
    deep = false
  for (let i = tableAt; i < path.length; i++) {
    const node = path[i]
    if (node === undefined) return id
    if (node.name === 'w:tr' && idOf(node) === id) return name + ' row ' + (rowsOf(grid).indexOf(node) + 1)
    if (node.name !== 'w:tc') continue
    const seat = seatOfCell(grid, node)
    if (seat === undefined) return id
    name += ' ' + columnLetters(seat.column) + (seat.row + 1)
    const next = nested ? path.slice(i + 1).find((x) => x.name === 'w:tbl') : undefined
    if (next === undefined) {
      if (e.name !== 'w:p') return name
      const number = [...paragraphsIn(elementsOf(node))].findIndex((p) => idOf(p) === id)
      return number < 0 || (number === 0 && !deep) ? name : name + ' paragraph ' + (number + 1)
    }
    const index = tablesIn(node).indexOf(next)
    if (index < 0) return id
    name += ' table ' + (index + 1)
    grid = next
    deep = true
  }
  return name
}
