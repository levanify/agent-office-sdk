import { child, elementsOf, everyElement, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { fieldSeats } from './field-results.ts'
import { isContents, fieldsIn } from './fields.ts'
import type { BlockId } from './ids.ts'
import { fieldName, fieldWords } from './inline.ts'
import { idOf } from './tree.ts'

const content = (p: Element): readonly Element[] => elementsOf(p).filter((c) => c.name !== 'w:pPr')
const bareMarks: ReadonlySet<string> = new Set([
  'w:bookmarkStart',
  'w:bookmarkEnd',
  'w:commentRangeStart',
  'w:commentRangeEnd',
  'w:permStart',
  'w:permEnd',
  'w:proofErr',
])
const isMark = (e: Element): boolean =>
  bareMarks.has(e.name) ||
  (e.name === 'w:r' &&
    elementsOf(e).some((c) => c.name === 'w:commentReference') &&
    elementsOf(e).every((c) => c.name === 'w:commentReference' || c.name === 'w:rPr'))
export const marksAround = (
  p: Element | undefined,
): { readonly start: readonly Element[]; readonly end: readonly Element[] } => {
  const all = p === undefined ? [] : [...everyElement(p)].filter(isMark),
    isStart = (e: Element): boolean => e.name.endsWith('Start')
  return { start: all.filter(isStart), end: all.filter((e) => !isStart(e)) }
}
const ends = (e: Element, kind: string): boolean =>
  [...everyElement(e)].some((x) => x.name === 'w:fldChar' && x.attributes['w:fldCharType'] === kind)
const hasWords = (e: Element): boolean => [...everyElement(e)].some((x) => x.name === 'w:t' || x.name === 'w:tab')
const without = (p: Element, gone: readonly Element[]): Element =>
  withChildren(
    p,
    elementsOf(p).filter((c) => !gone.includes(c)),
  )

export interface ContentsLines {
  readonly holder: Element
  readonly paragraphs: readonly Element[]
  readonly lines: readonly Element[]
  readonly opening: readonly Element[]
  readonly closing: Element
  readonly tail: Element | undefined
}
export function linesIn(doc: DocReader, paragraphs: readonly Element[]): ContentsLines | undefined {
  const [first] = paragraphs,
    last = paragraphs.at(-1),
    id = first === undefined ? undefined : idOf(first),
    story = id === undefined ? undefined : doc.storyOf(id)
  if (first === undefined || last === undefined || id === undefined || story === undefined) return undefined
  const holder = story.pathTo(id).at(-2) ?? story.container,
    at = elementsOf(holder).indexOf(first),
    beside = elementsOf(holder).slice(at, at + paragraphs.length)
  if (
    (holder.name !== 'w:body' && holder.name !== 'w:sdtContent') ||
    at < 0 ||
    beside.some((e, i) => e !== paragraphs[i]) ||
    paragraphs.some((p) => child(child(p, 'w:pPr'), 'w:sectPr') !== undefined)
  )
    return undefined
  const start = content(first),
    until = start.findIndex((e) => ends(e, 'separate')),
    opening = start.slice(0, until + 1).filter((e) => !isMark(e)),
    shown = content(last).filter((e) => !isMark(e)),
    closing = shown.at(-1)
  if (
    until < 0 ||
    opening.some((e) => e.name !== 'w:r' || hasWords(e)) ||
    closing?.name !== 'w:r' ||
    !ends(closing, 'end') ||
    hasWords(closing)
  )
    return undefined
  const tail = last !== first && shown.length === 1 ? last : undefined
  const lines = paragraphs
    .filter((p) => p !== tail)
    .map((p) =>
      p === first || p === last ? without(p, [...(p === first ? opening : []), ...(p === last ? [closing] : [])]) : p,
    )
  return { holder, paragraphs, lines, opening, closing, tail }
}
export const inField = (
  opening: readonly Element[],
  lines: readonly Element[],
  closing: readonly Element[],
): readonly Element[] =>
  lines.map((p, i) => {
    const settings = child(p, 'w:pPr'),
      begins = i === 0 ? opening : [],
      finishes = i === lines.length - 1 ? closing : []
    return begins.length + finishes.length === 0
      ? p
      : withChildren(p, [...(settings === undefined ? [] : [settings]), ...begins, ...content(p), ...finishes])
  })
export const paragraphsOf = (
  { opening, closing, tail }: ContentsLines,
  lines: readonly Element[],
): readonly Element[] =>
  tail === undefined ? inField(opening, lines, [closing]) : [...inField(opening, lines, []), tail]
export interface ContentsField {
  readonly code: string
  readonly paragraphs: readonly Element[]
}
export interface ContentsThere {
  readonly blocks: readonly Element[]
  readonly from: number
  readonly to: number
  readonly fields: readonly ContentsField[]
}
export function contentsIn(doc: DocReader): ContentsThere {
  const all = doc.paragraphs,
    { blocks } = doc.body
  const fields = all.some((p) => doc.holds(p).contents)
    ? fieldsIn(all)
        .filter(isContents)
        .map((f) => ({ code: f.code, paragraphs: f.paragraphs.flatMap((id) => doc.find(id) ?? []) }))
    : []
  const inside = new Set(fields.flatMap((f) => f.paragraphs)),
    holds = (b: Element): boolean => doc.paragraphsOf(b).some((p) => inside.has(p))
  return {
    blocks,
    from: inside.size === 0 ? 0 : blocks.findIndex(holds),
    to: inside.size === 0 ? -1 : blocks.findLastIndex(holds),
    fields,
  }
}
export function contentsAfter(doc: DocReader, before: ContentsThere): ContentsThere {
  const { blocks } = doc.body,
    { blocks: had, from, to, fields } = before,
    most = Math.min(had.length, blocks.length),
    holdsFields = (b: Element): boolean => doc.holds(b).fields
  let start = 0,
    end = 0
  while (start < most && had[start] === blocks[start]) start++
  while (end < most - start && had[had.length - 1 - end] === blocks[blocks.length - 1 - end]) end++
  const moved = had.length - end <= from ? blocks.length - had.length : 0,
    isApart = start > to || had.length - end <= from
  return !isApart ||
    had.slice(start, had.length - end).some(holdsFields) ||
    blocks.slice(start, blocks.length - end).some(holdsFields)
    ? contentsIn(doc)
    : { blocks, from: from + moved, to: to + moved, fields }
}
export const leadsTo = (p: Element): string | undefined => {
  const seat = fieldSeats(p).find((f) => fieldName(f.code) === 'PAGEREF')
  return (
    (seat === undefined ? undefined : fieldWords(seat.code)[1]) ??
    [...everyElement(p)].find((e) => e.name === 'w:hyperlink')?.attributes['w:anchor']
  )
}
export function linesAlone(shape: ContentsLines): ContentsLines {
  const lead = shape.lines.filter((p) => leadsTo(p) !== undefined)
  return lead.length === 0 ? shape : { ...shape, lines: lead }
}
export interface FollowedContents {
  readonly holder: Element
  readonly paragraphs: readonly BlockId[]
  readonly lines: ReadonlySet<BlockId>
}
export const followedContents = (doc: DocReader): readonly FollowedContents[] =>
  doc.contentsFields.flatMap(({ paragraphs }) => {
    const whole = linesIn(doc, paragraphs)
    return whole === undefined
      ? []
      : [
          {
            holder: whole.holder,
            paragraphs: paragraphs.flatMap((p) => idOf(p) ?? []),
            lines: new Set(linesAlone(whole).lines.flatMap((p) => idOf(p) ?? [])),
          },
        ]
  })
