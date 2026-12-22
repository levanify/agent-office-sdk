import { compareText, lower } from '@office/draw'
import { child, childrenOf, element, textOf, type Element } from '@office/ooxml'
import { z } from 'zod'
import { fieldRuns, fieldSeats, type FieldSeat } from './field-results.ts'
import { sharedName } from './ids.ts'
import { tagOf } from './inline.ts'
import { bookmark } from './marks.ts'
import { runOf } from './text-changes.ts'
import { sameTree } from './tree.ts'

const level = z
  .string()
  .trim()
  .min(1)
  .max(80)
  .regex(/^[^"\\:\p{Cc}]+$/u)
export const subjectLevels = z.array(level).min(1).max(3)
export const sortLanguage = z.enum(['en', 'de', 'sv'])
export type SortLanguage = z.infer<typeof sortLanguage>
export interface IndexMark {
  readonly name: string
  readonly levels: readonly string[]
  readonly section: number
}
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
export const isIndexMark = (node: Element) => indexTag(node).startsWith(mark)
export function markFor(number: string, name: string, levels: readonly string[]): Element {
  const { start, end } = bookmark(number, name)
  return control(mark + name, [start, ...fieldRuns('XE "' + levels.join(':') + '"', ''), end])
}
export function markIn(node: Element) {
  const tag = indexTag(node)
  if (!tag.startsWith(mark)) return undefined
  const name = tag.slice(mark.length),
    content = child(node, 'w:sdtContent')
  const id = child(content, 'w:bookmarkStart')?.attributes['w:id']
  const code = fieldSeats(node)[0]?.code
  const levels = subjectLevels.safeParse(code?.match(/^XE "([^"]+)"$/u)?.[1]?.split(':'))
  if (
    !/^_Idx\w{1,32}$/.test(name) ||
    id === undefined ||
    !levels.success ||
    !sameTree(node, markFor(id, name, levels.data))
  )
    return undefined
  return { levels: levels.data, name }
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
  return control(heading + locale, [runOf('Subject index', undefined)])
}
export function languageOf(node: Element) {
  const language = sortLanguage.safeParse(indexTag(node).slice(heading.length))
  return language.success && sameTree(node, indexHeading(language.data)) ? language.data : undefined
}
const labelFor = (terms: string) => terms.replaceAll(':', ' › ') + '  '
export function indexLine(
  terms: string,
  entries: readonly Pick<IndexMark, 'section' | 'name'>[],
  cache?: readonly string[],
) {
  const caption = labelFor(terms)
  return control(row + sharedName(caption), [
    runOf(caption, undefined),
    ...entries.map(({ name, section }, i) =>
      element('w:hyperlink', { 'w:anchor': name, 'w:tooltip': 'Section ' + section }, [
        element('w:fldSimple', { 'w:instr': ' PAGEREF ' + name + ' \\h ' }, [
          runOf(cache?.[i] ?? (i === 0 ? '?' : ', ?'), undefined),
        ]),
      ]),
    ),
  ])
}
function linksOf(node: Element) {
  return childrenOf(child(node, 'w:sdtContent'), 'w:hyperlink').map((link) => ({
    name: link.attributes['w:anchor'] ?? '',
    section: Number(link.attributes['w:tooltip']?.slice(8)),
  }))
}
export function indexRow(node: Element) {
  if (!indexTag(node).startsWith(row)) return undefined
  const contents = child(node, 'w:sdtContent')
  const links = linksOf(node),
    text = textOf(child(contents, 'w:r'))
  const cache = childrenOf(contents, 'w:hyperlink').map(textOf)
  if (
    !text.endsWith('  ') ||
    links.length === 0 ||
    links.some((link) => !/^_Idx\w{1,32}$/.test(link.name) || !Number.isInteger(link.section))
  )
    return undefined
  const label = text.slice(0, -2),
    terms = label.replaceAll(' › ', ':')
  if (!sameTree(node, indexLine(terms, links, cache))) return undefined
  return { label, destinations: links.map((link) => link.name) }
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
  readonly field: Element
  readonly page: string
  readonly section: number
}
export function indexLabels(p: Element, value: (seat: FieldSeat) => string | undefined) {
  const node = childrenOf(p, 'w:sdt').find((e) => indexTag(e).startsWith(row))
  if (node === undefined) return undefined
  const links = linksOf(node),
    seats = fieldSeats(p)
  if (links.length !== seats.length) return undefined
  const results = new Map<Element, string>(),
    labels: Label[] = []
  for (const [i, seat] of seats.entries()) {
    const link = links[i]
    if (link === undefined || seat.code !== 'PAGEREF ' + link.name + ' \\h') return undefined
    const page = value(seat)
    if (page === undefined) return undefined
    const previous = labels.at(-1)
    results.set(seat.start, '')
    if (page !== previous?.page || link.section !== previous.section)
      labels.push({ field: seat.start, page, section: link.section })
  }
  let before: Label | undefined
  for (const [i, label] of labels.entries()) {
    const next = labels[i + 1]
    const joins = (a: Label | undefined, b: Label | undefined) =>
      a !== undefined &&
      b !== undefined &&
      /^[1-9]\d*$/.test(a.page) &&
      /^[1-9]\d*$/.test(b.page) &&
      a.section === b.section &&
      Number(a.page) + 1 === Number(b.page)
    const continues = joins(before, label)
    if (!continues || !joins(label, next))
      results.set(label.field, (i === 0 ? '' : continues ? '–' : ', ') + label.page)
    before = label
  }
  return results
}
