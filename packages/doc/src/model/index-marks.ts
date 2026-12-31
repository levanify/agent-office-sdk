import { readAs, subjectLevels, sortLanguage } from '@office/core'
export { subjectLevels, sortLanguage }
import { compareText, lower } from '@office/draw'
import { child, childrenOf, element, elementsOf, everyElement, textOf, withChildren, type Element } from '@office/ooxml'
import { Result } from 'effect'
import { fieldRuns, fieldSeats, saidBy, type FieldSeat } from './field-results.ts'
import { sharedName } from './ids.ts'
import { tagOf } from './inline.ts'
import { bookmark } from './marks.ts'
import { runOf } from './text-changes.ts'

export type SortLanguage = typeof sortLanguage.Type
export interface IndexMark {
  readonly name: string
  readonly levels: readonly string[]
  readonly section: number
}
const title = 'Subject index'
const heading = 'ao-index-heading-'
const row = 'ao-index-row-'
const mark = 'ao-index-mark-'
const control = (tag: string, contents: readonly Element[]) =>
  element('w:sdt', {}, [
    element('w:sdtPr', {}, [element('w:tag', { 'w:val': tag })]),
    element('w:sdtContent', {}, contents),
  ])
export const indexTag = (node: Element) => (node.name === 'w:sdt' ? (tagOf(node) ?? '') : '')
export const isIndexLine = (node: Element) => indexTag(node).startsWith(heading) || indexTag(node).startsWith(row)
const unseen: ReadonlySet<string> = new Set(['w:noProof', 'w:webHidden', 'w:lang'])
const ours: ReadonlySet<string> = new Set([
  'w:r',
  'w:t',
  'w:fldChar',
  'w:instrText',
  'w:fldSimple',
  'w:hyperlink',
  'w:bookmarkStart',
  'w:bookmarkEnd',
  'w:proofErr',
  'w:lastRenderedPageBreak',
])
const onlyOurs = (parent: Element): boolean =>
  elementsOf(parent).every((one) =>
    one.name === 'w:rPr' ? elementsOf(one).every((look) => unseen.has(look.name)) : ours.has(one.name) && onlyOurs(one),
  )
const bookmarksIn = (parent: Element): readonly string[] =>
  [...everyElement(parent)].flatMap((one) =>
    one.name === 'w:bookmarkStart' && one.attributes['w:name'] !== '_GoBack' ? [one.attributes['w:name'] ?? ''] : [],
  )
function wordsBeside(parent: Element, seats: readonly FieldSeat[]): string {
  const results = new Set(seats.flatMap((seat) => seat.results))
  const words = (one: Element): string =>
    results.has(one) || one.name === 'w:instrText'
      ? ''
      : one.name === 'w:t'
        ? textOf(one)
        : elementsOf(one).map(words).join('')
  return words(parent)
}
export const isIndexMark = (node: Element) => indexTag(node).startsWith(mark)
export function markFor(number: string, name: string, levels: readonly string[]): Element {
  const { start, end } = bookmark(number, name)
  return control(mark + name, [start, ...fieldRuns('XE "' + levels.join(':') + '"', ''), end])
}
export function markIn(node: Element) {
  const tag = indexTag(node),
    content = child(node, 'w:sdtContent')
  if (!tag.startsWith(mark) || content === undefined || !onlyOurs(content)) return undefined
  const name = tag.slice(mark.length),
    seats = fieldSeats(content),
    [seat] = seats,
    bookmarks = bookmarksIn(content)
  const levels = readAs(subjectLevels, seat?.code.match(/^XE "([^"]+)"$/u)?.[1]?.split(':'))
  if (
    !/^_Idx\w{1,32}$/.test(name) ||
    seat === undefined ||
    seats.length !== 1 ||
    Result.isFailure(levels) ||
    saidBy(seat) !== '' ||
    wordsBeside(content, seats) !== '' ||
    bookmarks.length !== 1 ||
    bookmarks[0] !== name
  )
    return undefined
  return { levels: levels.success, name }
}
const weight = (word: string, locale: SortLanguage): string => {
  const folded = lower(word.normalize('NFC'))
  if (locale === 'sv') return folded.replaceAll('å', '\uE000').replaceAll('ä', '\uE001').replaceAll('ö', '\uE002')
  if (locale === 'de') return folded.replaceAll('ä', 'ae').replaceAll('ö', 'oe').replaceAll('ü', 'ue')
  return folded
}
export function orderedMarks(marks: readonly IndexMark[], locale: SortLanguage) {
  const groups = new Map<string, IndexMark[]>()
  for (const entry of marks) {
    const key = entry.levels.join(':')
    const all = groups.get(key)
    if (all === undefined) groups.set(key, [entry])
    else all.push(entry)
  }
  return [...groups.entries()].sort(([a], [b]) => {
    const left = a.split(':'),
      right = b.split(':')
    for (const [i, x] of left.entries()) {
      const y = right[i]
      if (y === undefined) return 1
      const gap = compareText(weight(x, locale), weight(y, locale))
      if (gap !== 0) return gap
    }
    if (left.length !== right.length) return left.length - right.length
    return a === b ? 0 : a < b ? -1 : 1
  })
}
export function indexHeading(locale: SortLanguage) {
  return control(heading + locale, [runOf(title, undefined)])
}
export function languageOf(node: Element) {
  const language = readAs(sortLanguage, indexTag(node).slice(heading.length)),
    content = child(node, 'w:sdtContent')
  return Result.isSuccess(language) &&
    content !== undefined &&
    onlyOurs(content) &&
    fieldSeats(content).length === 0 &&
    bookmarksIn(content).length === 0 &&
    !elementsOf(content).some((one) => one.name === 'w:hyperlink') &&
    wordsBeside(content, []) === title
    ? language.success
    : undefined
}
const labelFor = (terms: string) => terms.replaceAll(':', ' › ') + '  '
const pageField = (name: string, said: string): Element =>
  element('w:fldSimple', { 'w:instr': ' PAGEREF ' + name + ' \\h ' }, [runOf(said, undefined)])
export function indexLine(terms: string, entries: readonly Pick<IndexMark, 'section' | 'name'>[]) {
  const caption = labelFor(terms)
  return control(row + sharedName(caption), [
    runOf(caption, undefined),
    ...entries.map(({ name, section }, i) =>
      element('w:hyperlink', { 'w:anchor': name, 'w:tooltip': 'Section ' + section }, [
        pageField(name, i === 0 ? '?' : ', ?'),
      ]),
    ),
  ])
}
interface Link {
  readonly element: Element
  readonly name: string
  readonly section: number
  readonly before: string
  readonly seat: FieldSeat
}
function linkIn(one: Element): Link | undefined {
  const name = one.attributes['w:anchor'] ?? '',
    section = Number(one.attributes['w:tooltip']?.slice(8)),
    seats = fieldSeats(one),
    [seat] = seats,
    before = wordsBeside(one, seats)
  return /^_Idx\w{1,32}$/.test(name) &&
    Number.isInteger(section) &&
    seat !== undefined &&
    seats.length === 1 &&
    seat.code === 'PAGEREF ' + name + ' \\h' &&
    ['', ', ', '–'].includes(before)
    ? { element: one, name, section, before, seat }
    : undefined
}
function lineIn(node: Element) {
  const content = child(node, 'w:sdtContent')
  if (!indexTag(node).startsWith(row) || content === undefined || !onlyOurs(content)) return undefined
  if (bookmarksIn(content).length > 0) return undefined
  const parts = elementsOf(content).filter((one) => one.name === 'w:r' || one.name === 'w:hyperlink'),
    first = parts.findIndex((one) => one.name === 'w:hyperlink'),
    links = parts.slice(first).map(linkIn),
    sound = links.flatMap((link) => (link === undefined ? [] : [link])),
    caption = parts
      .slice(0, first)
      .map((one) => wordsBeside(one, []))
      .join('')
  return first > 0 &&
    sound.length === links.length &&
    caption.endsWith('  ') &&
    indexTag(node) === row + sharedName(caption)
    ? { label: caption.slice(0, -2), links: sound, content }
    : undefined
}
export function indexRow(node: Element) {
  const line = lineIn(node)
  return line === undefined ? undefined : { label: line.label, destinations: line.links.map((link) => link.name) }
}
export function subjectInfo(p: Element) {
  const marks: { readonly levels: readonly string[]; readonly name: string }[] = []
  for (const node of childrenOf(p, 'w:sdt')) {
    const item = markIn(node)
    if (item !== undefined) marks.push(item)
    if (isIndexLine(node)) {
      const collation = languageOf(node)
      if (collation !== undefined) return { subjectCollation: collation }
      const entry = indexRow(node)
      if (entry !== undefined) return { subjectEntry: entry }
    }
  }
  return marks.length === 0 ? {} : { subjectMarks: marks }
}
interface Label {
  readonly link: Link
  readonly page: string
  readonly before: string
}
const unknown = '?'
const rowIn = (p: Element) => {
  const node = elementsOf(p).find((one) => indexTag(one).startsWith(row)),
    line = node === undefined ? undefined : lineIn(node)
  if (node === undefined || line === undefined || line.links.some((link) => link.before !== '')) return undefined
  const seats = new Map(fieldSeats(p).map((seat) => [seat.start, seat]))
  return {
    node,
    ...line,
    links: line.links.map((link) => ({ ...link, seat: seats.get(link.seat.start) ?? link.seat })),
  }
}
const follows = (a: Label | undefined, b: Label | undefined): boolean =>
  a !== undefined &&
  b !== undefined &&
  /^[1-9]\d*$/.test(a.page) &&
  /^[1-9]\d*$/.test(b.page) &&
  a.link.section === b.link.section &&
  Number(a.page) + 1 === Number(b.page)
function labelled(
  links: readonly Link[],
  value: (seat: FieldSeat) => string | undefined,
  each: 'known' | 'also unknown',
): readonly Label[] | undefined {
  const pages: Label[] = []
  for (const link of links) {
    const page = value(link.seat),
      last = pages.at(-1)
    if (page === undefined) return undefined
    if (page !== last?.page || link.section !== last.link.section || (each === 'also unknown' && page === unknown))
      pages.push({ link, page, before: last === undefined ? '' : ', ' })
  }
  return pages.flatMap((one, i) => {
    const continues = follows(pages[i - 1], one)
    return continues && follows(one, pages[i + 1]) ? [] : [continues ? { ...one, before: '–' } : one]
  })
}
export function indexLabels(p: Element, value: (seat: FieldSeat) => string | undefined) {
  const line = rowIn(p),
    labels = line === undefined ? undefined : labelled(line.links, value, 'known')
  return line === undefined || labels === undefined
    ? undefined
    : new Map([
        ...line.links.map(({ seat }) => [seat.start, ''] as const),
        ...labels.map(({ link, before, page }) => [link.seat.start, before + page] as const),
      ])
}
export function indexForWord(p: Element, value: (seat: FieldSeat) => string | undefined): Element | undefined {
  const line = rowIn(p),
    labels = line === undefined ? undefined : labelled(line.links, value, 'also unknown')
  if (line === undefined || labels === undefined) return undefined
  const links = new Map(
    labels.map(({ link, before, page }) => [
      link.element,
      withChildren(link.element, [...(before === '' ? [] : [runOf(before, undefined)]), pageField(link.name, page)]),
    ]),
  )
  const content = withChildren(
    line.content,
    elementsOf(line.content).flatMap((one) => (one.name === 'w:hyperlink' ? (links.get(one) ?? []) : [one])),
  )
  const swapped = (parent: Element, from: Element, to: Element): Element =>
    withChildren(
      parent,
      parent.children.map((one) => (one === from ? to : one)),
    )
  return swapped(p, line.node, swapped(line.node, line.content, content))
}
export function indexToFill(p: Element): Element {
  const waits = rowIn(p)?.links.some(({ seat }) => seat.start.name === 'w:fldSimple' && saidBy(seat).endsWith(unknown))
  return (waits === true ? indexForWord(p, () => unknown) : undefined) ?? p
}
