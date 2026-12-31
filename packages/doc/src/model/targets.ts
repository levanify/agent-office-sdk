import { taking, isRefusal, refuse, some, UserText, type Context, type NonEmpty, type Refusal } from '@office/core'
import { child, elementsOf, type Element } from '@office/ooxml'
import { Schema } from 'effect'
import { describe, locate, type Spot } from './address.ts'
import { whyNoPlaceBehind } from './contents-kept.ts'
import { followedContents } from './contents-lines.ts'
import type { DocReader } from './doc.ts'
import { paragraphsIn } from './flow.ts'
import { BlockId, markOf } from './ids.ts'
import { keptBlocks, keptXml, markOfTree, type Step } from './steps.ts'
import { columnLetters, isCovered, seatOfCell, startOf } from './table-grid.ts'
import { idOf, valueOf } from './tree.ts'
const readBlockId = Schema.decodeUnknownSync(BlockId)

export const At = Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(2_000)).annotate({
  description:
    'Such as "paragraph 12", "table 2 B3", "Results > Margin, paragraph 2", a heading, "footnote 1", or an ID that a reply gave',
})
export const TextPart = Schema.Union([
  taking({
    find: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(10_000)),
    which: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(1))),
  }).annotate({ description: 'The words themselves, and which time they appear if it is more than once' }),
  taking({
    from: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0)),
    to: Schema.Int.check(Schema.isGreaterThanOrEqualTo(0)),
  }).annotate({ description: 'Letters counted from 0. A new paragraph counts as one' }),
])
export type TextPart = typeof TextPart.Type
const OneOf = Schema.Union([
  Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(10_000)),
  taking({
    find: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(10_000)),
    which: Schema.Int.check(Schema.isGreaterThanOrEqualTo(1)),
  }),
])
export const Before = OneOf.annotate({
  description:
    'Or the words that the second paragraph begins with. If they appear more than once: { "find": "In 2030", "which": 2 }',
})
export const Behind = OneOf.annotate({
  description:
    'The words that it stands behind. If they appear more than once: { "find": "in 2030", "which": 2 }. Left out means the end',
})
export const Where = Schema.Union([
  Schema.Literal('start'),
  Schema.Literal('end'),
  taking({ after: At }),
  taking({ before: At }),
]).annotate({ description: '"start", "end", { "after": "paragraph 3" } or { "before": "table 2" }' })
export type Where = typeof Where.Type
export type Invalid = Refusal<'invalid'>

export interface FoundBlock {
  readonly id: BlockId
  readonly element: Element
  readonly spot: Spot
}
function coveredAt(doc: DocReader, id: BlockId, address: string): Invalid | undefined {
  let table: Element | undefined
  for (const e of doc.storyOf(id)?.pathTo(id) ?? []) {
    if (e.name === 'w:tbl') table = e
    const seat = e.name === 'w:tc' && table !== undefined ? seatOfCell(table, e) : undefined
    if (table === undefined || seat === undefined || !isCovered(seat)) continue
    const start = startOf(table, seat.row, seat.column),
      own = idOf(table)
    return refuse(
      'invalid',
      `${address} is covered by a merged cell. ${start === undefined || own === undefined ? 'Name the one that begins above it' : `Name ${describe(doc, own, table)} ${columnLetters(seat.column)}${start + 1}`}`,
    )
  }
  return undefined
}
export function found(doc: DocReader, address: string): FoundBlock | Invalid {
  const spot = locate(doc, address),
    element = spot === undefined ? undefined : doc.find(spot.block)
  if (spot !== undefined && element !== undefined)
    return coveredAt(doc, spot.block, address) ?? { id: spot.block, element, spot }
  const last = doc.blocks.at(-1)
  return refuse(
    'invalid',
    `There is no "${address}", or there is more than one. This document has ${doc.blocks.findLast((b) => b.kind === 'paragraph')?.number ?? 0} paragraphs and ${doc.blocks.findLast((b) => b.kind === 'table')?.number ?? 0} tables${last === undefined ? '' : `, and ends with ${last.kind} ${last.number}`}`,
  )
}
export function paragraphAt(doc: DocReader, address: string): FoundBlock | Invalid {
  const at = found(doc, address)
  if (isRefusal(at)) return at
  if (at.element.name === 'w:p') return at
  const inside = [...paragraphsIn(elementsOf(at.element))],
    only = inside.length === 1 ? inside[0] : undefined,
    id = only === undefined ? undefined : idOf(only)
  if (only !== undefined && id !== undefined && at.element.name !== 'w:tbl')
    return { id, element: only, spot: { block: id } }
  return refuse(
    'invalid',
    at.element.name === 'w:tbl'
      ? `${address} is a table. Name a cell, such as "${address} B2"`
      : `${address} is not a paragraph. Name one inside it`,
  )
}
export function blocksAt(doc: DocReader, addresses: readonly string[]): NonEmpty<FoundBlock> | Invalid {
  const all = new Map<string, FoundBlock>()
  for (const address of addresses) {
    const at = found(doc, address)
    if (isRefusal(at)) return at
    if (at.element.name !== 'w:p' && at.element.name !== 'w:tbl')
      return refuse('invalid', `${address} is not a paragraph or a table`)
    if (all.has(at.id)) return refuse('invalid', `${address} is named twice`)
    all.set(at.id, at)
  }
  const inside = [...all.values()].find((b) =>
    (doc.storyOf(b.id)?.pathTo(b.id) ?? []).some((e) => idOf(e) !== b.id && all.has(idOf(e) ?? '')),
  )
  return inside === undefined
    ? (some([...all.values()]) ?? refuse('invalid', 'Name at least one block'))
    : refuse('invalid', `${describe(doc, inside.id, inside.element)} is inside a table that is named as well`)
}
export interface TextPlace {
  readonly id: BlockId
  readonly holder: Element
  readonly paragraphs: NonEmpty<Element>
  readonly text: string
  readonly words: Stretch | undefined
}
export function textAt(doc: DocReader, address: string): TextPlace | Invalid {
  const at = found(doc, address)
  if (isRefusal(at)) return at
  const { element } = at,
    paragraphs = some(
      element.name === 'w:p'
        ? [element]
        : element.name === 'w:tc' || element.name === 'w:footnote' || element.name === 'w:endnote'
          ? [...paragraphsIn(elementsOf(element))]
          : [],
    )
  if (paragraphs === undefined)
    return refuse(
      'invalid',
      element.name === 'w:tbl'
        ? `${address} is a table. Name a cell, such as "${address} B2"`
        : `${address} holds no text of its own`,
    )
  if (element.name === 'w:tc' && elementsOf(element).some((c) => c.name === 'w:tbl'))
    return refuse('invalid', `${address} holds a table. Name a paragraph in it`)
  const text = paragraphs.map((p) => doc.inline(p).text).join('\n'),
    { words } = at.spot
  return words !== undefined && markOf(text) !== words.was
    ? haveChanged()
    : { id: at.id, holder: element, paragraphs, text, words }
}
const haveChanged = (): Invalid => refuse('invalid', 'The words there have changed since. Read that paragraph again')
type OneOf = typeof OneOf.Type
interface AtWords {
  readonly before?: OneOf | undefined
  readonly behind?: OneOf | undefined
  readonly offset?: number | undefined
}
export function offsetAt(
  doc: DocReader,
  { element, spot }: FoundBlock,
  { before, behind, offset }: AtWords,
  side: 'from' | 'to' = 'to',
): number | Invalid {
  const { text } = doc.inline(element),
    find = before ?? behind,
    words = find === undefined ? spot.words : stretchOf(text, typeof find === 'string' ? { find } : find)
  if (isRefusal(words)) return words
  if (find === undefined && spot.words !== undefined && markOf(text) !== spot.words.was) return haveChanged()
  return offsetIn(text, words?.[side] ?? offset ?? text.length)
}
export interface Stretch {
  readonly from: number
  readonly to: number
}
const halves = (text: string, at: number): boolean =>
  /^[\uDC00-\uDFFF]/.test(text.slice(at, at + 1)) && /[\uD800-\uDBFF]$/.test(text.slice(0, at))
export function offsetIn(text: string, at: number): number | Invalid {
  if (at > text.length) return refuse('invalid', `That paragraph has ${text.length} letters`)
  return halves(text, at)
    ? refuse('invalid', `Offset ${at} is in the middle of one sign, such as an emoji. Take ${at - 1} or ${at + 1}`)
    : at
}
export const stretchAt = ({ text, words }: TextPlace, part: TextPart | undefined): Stretch | Invalid =>
  stretchOf(text, part ?? words)
export function stretchOf(text: string, part: TextPart | undefined): Stretch | Invalid {
  const found = stretchSaid(text, part)
  if (isRefusal(found)) return found
  const from = offsetIn(text, found.from),
    to = offsetIn(text, found.to)
  return isRefusal(from) ? from : isRefusal(to) ? to : found
}
function stretchSaid(text: string, part: TextPart | undefined): Stretch | Invalid {
  if (part === undefined) return { from: 0, to: text.length }
  if ('from' in part)
    return part.to >= part.from && part.to <= text.length
      ? { from: part.from, to: part.to }
      : refuse('invalid', `That text has ${text.length} letters`)
  const starts: number[] = []
  for (let at = text.indexOf(part.find); at >= 0; at = text.indexOf(part.find, at + part.find.length)) starts.push(at)
  if (starts.length === 0) return refuse('invalid', `"${part.find}" is not in that text`)
  if (starts.length > 1 && part.which === undefined)
    return refuse(
      'invalid',
      `"${part.find}" appears ${starts.length} times there. Say which one, such as { "find": ${JSON.stringify(part.find)}, "which": 1 }`,
    )
  const from = starts[(part.which ?? 1) - 1]
  return from === undefined
    ? refuse('invalid', `"${part.find}" appears only ${starts.length} times there`)
    : { from, to: from + part.find.length }
}

const clean = (text: string): string => text.replace(/[^0-9A-Za-z]/g, '')
export const fresh = (context: Pick<Context, 'ids'>): string => clean(context.ids.next())
export function newBlockId(doc: DocReader, context: Pick<Context, 'ids'>, pending?: ReadonlySet<BlockId>): BlockId {
  const base = `k_${fresh(context)}`
  let id = readBlockId(base)
  for (let i = 1; pending?.has(id) === true || doc.find(id) !== undefined; i++)
    id = readBlockId(`${base}x${i.toString(36)}`)
  return id
}
export const instead = (doc: DocReader, next: Element): Step | undefined => {
  const id = idOf(next),
    before = id === undefined ? undefined : doc.find(id)
  return id === undefined || before === undefined
    ? undefined
    : { kind: 'instead', of: id, was: markOfTree(before), xml: keptXml(next) }
}
export const insteadOf = (doc: DocReader, all: readonly Element[]): readonly Step[] =>
  all.flatMap((next) => instead(doc, next) ?? [])

export interface Seat {
  readonly inside: BlockId
  readonly after: BlockId | null
}
export function seatAt(doc: DocReader, where: Where): Seat | Invalid {
  const { body } = doc,
    tops = body.blocks,
    last = tops.findLast((b) => b.name !== 'w:sectPr')
  if (where === 'start') return { inside: body.id, after: null }
  if (where === 'end') return { inside: body.id, after: last === undefined ? null : (idOf(last) ?? null) }
  const at = found(doc, 'after' in where ? where.after : where.before)
  if (isRefusal(at)) return at
  const seat = 'after' in where ? seatAfter(doc, behindContents(doc, at.id)) : seatBefore(doc, at.id)
  return isRefusal(seat) ? seat : (whyNoPlaceBehind(doc, seat.after) ?? seat)
}
const wraps: ReadonlySet<string> = new Set(['w:sdt', 'w:sdtContent', 'w:customXml']),
  rowsOrWords: ReadonlySet<string> = new Set(['w:tbl', 'w:tr', 'w:p'])
const isBlock = (e: Element, at: number, path: readonly Element[]): boolean =>
  e.name === 'w:p' ||
  e.name === 'w:tbl' ||
  ((e.name === 'w:sdt' || e.name === 'w:customXml') &&
    !rowsOrWords.has(path.slice(0, at).findLast((x) => !wraps.has(x.name))?.name ?? ''))
function parentOf(
  doc: DocReader,
  id: BlockId,
): { readonly inside: BlockId; readonly children: readonly Element[]; readonly id: BlockId } | Invalid {
  const story = doc.storyOf(id),
    path = story?.pathTo(id) ?? [],
    at = path.findLastIndex(isBlock),
    block = path[at],
    above = path[at - 1],
    own = block === undefined ? undefined : idOf(block)
  if (story === undefined || block === undefined || own === undefined)
    return refuse('invalid', 'Nothing can be put beside that. Name a paragraph or a table')
  const inside = above === undefined ? story.id : idOf(above)
  return inside === undefined
    ? refuse('invalid', 'Nothing can be put beside that')
    : { inside, children: above === undefined ? story.blocks : elementsOf(above), id: own }
}
function behindContents(doc: DocReader, id: BlockId): BlockId {
  const holder = followedContents(doc).find((c) => c.paragraphs.at(-1) === id)?.holder,
    control =
      holder?.name !== 'w:sdtContent' || idOf(elementsOf(holder).at(-1) ?? holder) !== id
        ? undefined
        : doc.storyOf(id)?.pathTo(id).at(-3)
  return (control === undefined ? undefined : idOf(control)) ?? id
}
export function seatAfter(doc: DocReader, id: BlockId): Seat | Invalid {
  const parent = parentOf(doc, id)
  return isRefusal(parent) ? parent : { inside: parent.inside, after: parent.id }
}
export function seatBefore(doc: DocReader, id: BlockId): Seat | Invalid {
  const parent = parentOf(doc, id)
  if (isRefusal(parent)) return parent
  const at = parent.children.findIndex((c) => idOf(c) === parent.id),
    before = parent.children.slice(0, at).findLast((c) => idOf(c) !== undefined)
  return { inside: parent.inside, after: before === undefined ? null : (idOf(before) ?? null) }
}
export const putting = (seat: Seat, blocks: readonly Element[]): Step => ({
  kind: 'put',
  inside: seat.inside,
  after: seat.after,
  xml: keptBlocks(blocks),
})

export const linkTag = (id: string): string => `office:${id}`
export function linksIn(elements: readonly Element[]): readonly string[] {
  const out: string[] = []
  const walk = (e: Element): void => {
    if (e.name === 'w:tag') {
      const value = e.attributes['w:val'] ?? ''
      if (value.startsWith('office:l_')) out.push(value.slice(7))
    }
    for (const c of e.children) if (typeof c !== 'string') walk(c)
  }
  elements.forEach(walk)
  return out
}
export function lostLinks(doc: DocReader, before: readonly Element[], after: readonly Element[]): readonly Step[] {
  const still = new Set(linksIn(after)),
    gone = new Set(linksIn(before).filter((id) => !still.has(id)))
  return gone.size === 0
    ? []
    : doc.margin.links.filter((l) => gone.has(l.id)).map((l) => ({ kind: 'link', id: l.id, link: null }))
}
export const keepsLinks = (lost: readonly Step[], may: boolean | undefined): Invalid | undefined =>
  lost.length > 0 && may !== true
    ? refuse('invalid', 'This would remove a linked number. Send "linksMayGo": true if the link may go')
    : undefined
export const styleNameOf = (p: Element): string | undefined => valueOf(child(p, 'w:pPr'), 'w:pStyle')
export const addressOfBlock = (doc: DocReader, e: Element): string => {
  const id = idOf(e)
  return id === undefined ? '' : describe(doc, id, e)
}
export const told = (text: string): UserText => Schema.decodeUnknownSync(UserText)(text)
