import { fieldLocked } from './page-fields.ts'
import { z } from 'zod'
import { Amount, CommentId, KeptXml, UserText, lastingText, listOf, record, type LastingTextSchema } from '@office/core'
import { ChartStep, Link, LinkId, Source, SourceId } from '@office/draw'
import { child, elementsOf, mapElements, readXml, withChildren, writeXml, type Element } from '@office/ooxml'
import { calculation } from './table-expression.ts'
import { fieldSeats, withResults } from './field-results.ts'
import { BlockId, markOf, PartPath, SlotKey, TextMark, TextOffset } from './ids.ts'

export const KeptBytes: LastingTextSchema<'KeptBytes'> = lastingText('KeptBytes', 70_000_000)
export type KeptBytes = z.infer<typeof KeptBytes>
const Relates = record({ id: SlotKey, type: UserText, target: UserText, external: z.boolean() })
const shared = Amount.optional()
const Owner = z.union([CommentId, LinkId, SourceId])
export const Anchored = record({ of: Owner, at: UserText })
const Anchor = record({ kind: z.literal('anchor'), of: Owner, at: UserText })
export type AnchorStep = z.infer<typeof Anchor>
const Carry = record({
  kind: z.literal('carry'),
  block: BlockId,
  was: TextMark,
  from: TextOffset,
  to: TextOffset,
  into: BlockId,
  at: TextOffset,
  now: TextMark,
  back: z.literal(true).optional(),
})
export type CarryStep = z.infer<typeof Carry>
const Near = record({ before: listOf(BlockId), after: listOf(BlockId), last: z.literal(true).optional() })
export type Neighbours = z.infer<typeof Near>
export const Step = z.discriminatedUnion('kind', [
  record({ kind: z.literal('instead'), of: BlockId, was: TextMark, xml: KeptXml }),
  record({ kind: z.literal('take'), ids: listOf(BlockId) }),
  record({ kind: z.literal('put'), inside: BlockId, after: BlockId.nullable(), near: Near.optional(), xml: KeptXml }),
  record({
    kind: z.literal('move'),
    ids: listOf(BlockId),
    inside: BlockId,
    after: BlockId.nullable(),
    near: Near.optional(),
  }),
  record({
    kind: z.literal('part'),
    path: PartPath,
    part: record({
      type: UserText,
      relations: listOf(Relates),
      xml: KeptXml.optional(),
      base64: KeptBytes.optional(),
    }).nullable(),
    shared,
  }),
  record({ kind: z.literal('relation'), path: PartPath, id: SlotKey, to: Relates.nullable(), shared }),
  record({ kind: z.literal('slot'), path: PartPath, key: SlotKey, xml: KeptXml.nullable(), shared }),
  record({ kind: z.literal('link'), id: LinkId, link: Link.nullable() }),
  record({ kind: z.literal('source'), id: SourceId, source: Source.nullable() }),
  Anchor,
  Carry,
  record({ kind: z.literal('title'), title: UserText }),
  record({ kind: z.literal('chart'), step: ChartStep }),
])
export type Step = z.infer<typeof Step>
export const Steps = record({
  steps: listOf(Step),
  count: Amount.optional(),
  shown: z.literal('to all').optional(),
  copies: listOf(BlockId).optional(),
})
export type Steps = z.infer<typeof Steps>

export const keptXml = (e: Element): KeptXml => KeptXml.parse(writeXml(e, false))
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
    return SlotKey.parse(['w:docPart', nameIn(child(about, 'w:category')), nameIn(about)].join('/'))
  }
  const id =
    e.attributes['w:styleId'] ??
    e.attributes['w:abstractNumId'] ??
    e.attributes['w:numId'] ??
    e.attributes['w:numPicBulletId']
  return SlotKey.parse(id === undefined ? e.name : `${e.name}/${id}`)
}
