import { isRefusal, refuse } from '@office/core'
import { child, element, type Element } from '@office/ooxml'
import { bookmarkOn, reservedMarks, wholeOfParagraph } from './bookmarks.ts'
import { inField, leadsTo, marksAround } from './contents-lines.ts'
import type { DocReader } from './doc.ts'
import { drawnWords } from './drawn-words.ts'
import { fieldName, fieldWords } from './inline.ts'
import { fieldSeats, fieldRuns } from './field-results.ts'
import { isContents, fieldsIn, readContentsCode, type ContentsChoice, type LongField } from './fields.ts'
import type { BlockId } from './ids.ts'
import type { Making } from './making.ts'
import { roomAt } from './measures.ts'
import { bookmarksOf } from './reference-numbers.ts'
import { found, type Invalid } from './targets.ts'
import { runOf } from './text-changes.ts'
import { idOf, setting, twips, valueOf, withId } from './tree.ts'

export interface Entry {
  readonly block: BlockId
  readonly level: number
  readonly label: string
  readonly text: string
}
const matchesCaption = (doc: DocReader, p: Element, caption: string) =>
  doc.holds(p).fields &&
  fieldSeats(p).some(
    (f) => fieldName(f.code) === 'SEQ' && fieldWords(f.code)[1]?.toLowerCase() === caption.toLowerCase(),
  )
export const listsStyleOf = (doc: DocReader, code: string, p: Element): boolean => {
  const choice = readContentsCode(code)
  if (choice.caption !== undefined) return matchesCaption(doc, p, choice.caption)
  const name = (doc.formatting.sheet.style(valueOf(child(p, 'w:pPr'), 'w:pStyle'))?.name ?? '').toLowerCase()
  return choice.styles.some(([listed]) => listed.toLowerCase() === name)
}
export function entriesFor(doc: DocReader, choice: ContentsChoice): readonly Entry[] {
  const { sheet } = doc.formatting,
    named = new Map(choice.styles.map(([name, level]) => [name.toLowerCase(), level])),
    lines = new Set(doc.contentsFields.flatMap((c) => c.paragraphs))
  return doc.blocks.flatMap((b) => {
    if (b.kind !== 'paragraph' || lines.has(b.element)) return []
    if (choice.caption !== undefined) {
      if (!matchesCaption(doc, b.element, choice.caption)) return []
      const text = drawnWords(doc, b.element).replaceAll(/\s+/g, ' ').trim()
      return text === '' ? [] : [{ block: b.id, level: 1, label: '', text }]
    }
    const own = child(b.element, 'w:pPr'),
      style = sheet.style(valueOf(own, 'w:pStyle')),
      listed = named.get((style?.name ?? '').toLowerCase()),
      outline = doc.formatting.paragraph(b.element).outline,
      direct = valueOf(own, 'w:outlineLvl') !== undefined
    const level =
        listed ??
        (outline === undefined || (direct && !choice.outline) || outline + 1 < choice.from || outline + 1 > choice.to
          ? undefined
          : outline + 1),
      text = level === undefined ? '' : drawnWords(doc, b.element).replaceAll(/\s+/g, ' ').trim()
    return level === undefined || text === '' ? [] : [{ block: b.id, level, label: doc.label(b.id)?.text ?? '', text }]
  })
}
export interface ContentsPlan {
  readonly code: string
  readonly choice: ContentsChoice
  readonly near: BlockId | null
  readonly first: BlockId
  readonly was?: readonly Element[]
}
export const contentsCode = (from: number, to: number): string => `TOC \\o "${from}-${to}" \\h \\z \\u`
const mark = (kind: string, dirty = false): Element =>
  element('w:r', {}, [element('w:fldChar', { 'w:fldCharType': kind, 'w:dirty': dirty ? 'true' : undefined })])
export const marksOn = (p: Element | undefined): readonly string[] =>
  p === undefined ? [] : bookmarksOf(p).flatMap(([kind, , name]) => (kind === 'start' ? [name] : []))
export const emptyLine = (style: string | undefined, caption?: string): Element =>
  element('w:p', {}, [
    element('w:pPr', {}, [style === undefined ? undefined : setting('w:pStyle', style)]),
    runOf(caption === undefined ? 'There are no headings yet' : 'There are no ' + caption + ' captions yet', undefined),
  ])
function linesKept(doc: DocReader, was: readonly Element[], entries: readonly Entry[]): ReadonlyMap<BlockId, Element> {
  const homes = new Map(
      entries.flatMap(({ block }, i) => {
        return marksOn(doc.find(block)).map((name) => [name, i] as const)
      }),
    ),
    kept = new Map<BlockId, Element>()
  let last = -1
  for (const p of was) {
    const at = homes.get(leadsTo(p) ?? ''),
      block = at === undefined ? undefined : entries[at]?.block
    if (at === undefined || at <= last || block === undefined) continue
    kept.set(block, p)
    last = at
  }
  return kept
}
export function contentsParagraphs(
  making: Making,
  { code, choice, near, first, was = [] }: ContentsPlan,
): readonly Element[] {
  const { doc } = making,
    entries = entriesFor(doc, choice),
    width = roomAt(doc, near).width,
    lineOf = linesKept(doc, was, entries),
    isFree = [...lineOf.values()].every((p) => idOf(p) !== first)
  const opening = [
      mark('begin', true),
      element('w:r', {}, [element('w:instrText', { 'xml:space': 'preserve' }, [` ${code} `])]),
      mark('separate'),
    ],
    style = (level: number): string => making.standard(`TOC${Math.min(6, level)}`)
  if (entries.length === 0) return inField(opening, [withId(emptyLine(style(1), choice.caption), first)], [mark('end')])
  const taken = reservedMarks(doc)
  return inField(
    opening,
    entries.map((entry, i) => {
      const p = doc.find(entry.block),
        name = p === undefined ? '' : bookmarkOn(making, entry.block, wholeOfParagraph(p), '_Toc', taken),
        start = 14 * (entry.level - 1)
      const tabs = element('w:tabs', {}, [
        ...(entry.label === ''
          ? []
          : [element('w:tab', { 'w:val': 'left', 'w:pos': twips(start + 14 + 8 * entry.level) })]),
        element('w:tab', { 'w:val': 'right', 'w:leader': 'dot', 'w:pos': twips(width) }),
      ])
      const link = element('w:hyperlink', { 'w:anchor': name, 'w:history': '1' }, [
        runOf(`${entry.label === '' ? '' : `${entry.label}\t`}${entry.text}\t`, undefined),
        ...fieldRuns(`PAGEREF ${name} \\h`, '?', undefined, true),
      ])
      const own = lineOf.get(entry.block),
        { start: opens, end: closes } = marksAround(own)
      return withId(
        element('w:p', {}, [
          element('w:pPr', {}, [setting('w:pStyle', style(entry.level)), tabs]),
          ...opens,
          link,
          ...closes,
        ]),
        (own === undefined ? undefined : idOf(own)) ?? (i === 0 && isFree ? first : making.block()),
      )
    }),
    [mark('end')],
  )
}
export interface ContentsThere {
  readonly field: LongField
  readonly paragraphs: readonly Element[]
}
export function contentsIn(doc: DocReader): readonly ContentsThere[] {
  return fieldsIn(doc.paragraphs)
    .filter(isContents)
    .map((field) => ({ field, paragraphs: field.paragraphs.flatMap((id) => doc.find(id) ?? []) }))
}
export function contentsAt(doc: DocReader, address: string | undefined): ContentsThere | Invalid {
  const all = contentsIn(doc),
    [only] = all,
    counted = /^contents\s+(\d+)$/i.exec(address ?? '')
  if (only === undefined) return refuse('invalid', 'There is no table of contents yet. Insert one first')
  if (address === undefined)
    return all.length === 1
      ? only
      : refuse('invalid', `There are ${all.length} tables of contents. Say which one, such as "contents 2"`)
  if (counted !== null)
    return all[Number(counted[1]) - 1] ?? refuse('invalid', `There are ${all.length} tables of contents`)
  const at = found(doc, address)
  if (isRefusal(at)) return at
  return (
    all.find((c) => c.field.paragraphs.includes(at.id)) ?? refuse('invalid', `${address} is not in a table of contents`)
  )
}
