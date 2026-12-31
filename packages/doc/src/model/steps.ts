import { fieldLocked } from './page-fields.ts'
import { Schema } from 'effect'
import {
  oneBy,
  Amount,
  CommentId,
  KeptXml,
  UserText,
  lastingText,
  listOf,
  record,
  type LastingTextSchema,
} from '@office/core'
import { ChartStep, Link, LinkId, Source, SourceId } from '@office/draw'
import { child, elementsOf, mapElements, readXml, withChildren, writeXml, type Element } from '@office/ooxml'
import { calculation } from './table-expression.ts'
import { fieldSeats, withResults } from './field-results.ts'
import { BlockId, markOf, PartPath, SlotKey, TextMark, TextOffset } from './ids.ts'

export const KeptBytes: LastingTextSchema<'KeptBytes'> = lastingText('KeptBytes', 70_000_000)
export type KeptBytes = typeof KeptBytes.Type
const Relates = record({ id: SlotKey, type: UserText, target: UserText, external: Schema.Boolean })
const shared = Schema.optional(Amount)
const Owner = Schema.Union([CommentId, LinkId, SourceId])
export const Anchored = record({ of: Owner, at: UserText })
const Anchor = record({ kind: Schema.Literal('anchor'), of: Owner, at: UserText })
export type AnchorStep = typeof Anchor.Type
const Carry = record({
  kind: Schema.Literal('carry'),
  block: BlockId,
  was: TextMark,
  from: TextOffset,
  to: TextOffset,
  into: BlockId,
  at: TextOffset,
  now: TextMark,
  back: Schema.optional(Schema.Literal(true)),
})
export type CarryStep = typeof Carry.Type
const Near = record({ before: listOf(BlockId), after: listOf(BlockId), last: Schema.optional(Schema.Literal(true)) })
export type Neighbours = typeof Near.Type
export const Step = oneBy('kind', [
  record({ kind: Schema.Literal('instead'), of: BlockId, was: TextMark, xml: KeptXml }),
  record({ kind: Schema.Literal('take'), ids: listOf(BlockId) }),
  record({
    kind: Schema.Literal('put'),
    inside: BlockId,
    after: Schema.NullOr(BlockId),
    near: Schema.optional(Near),
    xml: KeptXml,
  }),
  record({
    kind: Schema.Literal('move'),
    ids: listOf(BlockId),
    inside: BlockId,
    after: Schema.NullOr(BlockId),
    near: Schema.optional(Near),
  }),
  record({
    kind: Schema.Literal('part'),
    path: PartPath,
    part: Schema.NullOr(
      record({
        type: UserText,
        relations: listOf(Relates),
        xml: Schema.optional(KeptXml),
        base64: Schema.optional(KeptBytes),
      }),
    ),
    shared,
  }),
  record({ kind: Schema.Literal('relation'), path: PartPath, id: SlotKey, to: Schema.NullOr(Relates), shared }),
  record({ kind: Schema.Literal('slot'), path: PartPath, key: SlotKey, xml: Schema.NullOr(KeptXml), shared }),
  record({ kind: Schema.Literal('link'), id: LinkId, link: Schema.NullOr(Link) }),
  record({ kind: Schema.Literal('source'), id: SourceId, source: Schema.NullOr(Source) }),
  Anchor,
  Carry,
  record({ kind: Schema.Literal('title'), title: UserText }),
  record({ kind: Schema.Literal('chart'), step: ChartStep }),
])
export type Step = typeof Step.Type
export const Steps = record({
  steps: listOf(Step),
  count: Schema.optional(Amount),
  shown: Schema.optional(Schema.Literal('to all')),
  copies: Schema.optional(listOf(BlockId)),
})
export type Steps = typeof Steps.Type

export const keptXml = (e: Element): KeptXml => Schema.decodeUnknownSync(KeptXml)(writeXml(e, false))
export const ownMark = '_TocH'
export function markOfTree(e: Element): TextMark {
  const text = writeXml(e, false)
  return markOf(text.includes('<w:fld') || text.includes(ownMark) ? writeXml(mapElements(e, withoutOwn), false) : text)
}
function withoutOwn(p: Element): Element {
  if (p.name !== 'w:p') return p
  const marks = new Set(
      elementsOf(p)
        .filter((e) => e.name === 'w:bookmarkStart' && e.attributes['w:name']?.startsWith(ownMark) === true)
        .map((e) => e.attributes['w:id']),
    ),
    plain =
      marks.size === 0
        ? p
        : withChildren(
            p,
            p.children.filter(
              (c) =>
                typeof c === 'string' ||
                (c.name !== 'w:bookmarkStart' && c.name !== 'w:bookmarkEnd') ||
                !marks.has(c.attributes['w:id']),
            ),
          )
  return withResults(
    plain,
    new Map(
      fieldSeats(plain)
        .filter(
          (f) => /^\s*(SEQ|REF|NOTEREF)\s/i.test(f.code) || (!fieldLocked(f) && calculation(f.code) !== undefined),
        )
        .map((f) => [f.start, '']),
    ),
  )
}
export const readKept = (xml: KeptXml): Element => readXml(xml)
export const keptBlocks = (blocks: readonly Element[]): KeptXml =>
  keptXml({ name: 'blocks', attributes: {}, children: blocks })
export const readBlocks = (xml: KeptXml): readonly Element[] => elementsOf(readXml(xml))
export function keyOf(e: Element): SlotKey {
  if (e.name === 'w:docPart') {
    const about = child(e, 'w:docPartPr'),
      nameIn = (parent: Element | undefined) => child(parent, 'w:name')?.attributes['w:val'] ?? ''
    return Schema.decodeUnknownSync(SlotKey)(['w:docPart', nameIn(child(about, 'w:category')), nameIn(about)].join('/'))
  }
  const id =
    e.attributes['w:styleId'] ??
    e.attributes['w:abstractNumId'] ??
    e.attributes['w:numId'] ??
    e.attributes['w:numPicBulletId']
  return Schema.decodeUnknownSync(SlotKey)(id === undefined ? e.name : `${e.name}/${id}`)
}
