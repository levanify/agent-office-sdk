import { Schema } from 'effect'
import { Amount, UserText, type LinkedRange, type LinkedValue } from '@office/core'
import type { Link } from '@office/draw'
import { describe, locate, readSpot } from '../model/address.ts'
import type { DocReader } from '../model/doc.ts'
import { tableRows, textOfBlock } from './block-words.ts'
import { markOf } from './marks.ts'

export type ValueAt = Omit<LinkedRange, 'artifact' | 'address' | 'revision'>
const asValue = (text: string): LinkedValue => {
  const said = text.trim()
  return said === ''
    ? { kind: 'missing' }
    : /^-?\d+(\.\d+)?$/.test(said)
      ? { kind: 'number', number: Schema.decodeUnknownSync(Amount)(Number(said)) }
      : { kind: 'text', text: Schema.decodeUnknownSync(UserText)(text) }
}
const isIn = (doc: DocReader, { at }: Link, place: string): boolean => {
  const spot = readSpot(at)
  return spot !== undefined && `${doc.placeOf(spot.block)}/`.startsWith(`${place}/`)
}
export function valueAt(doc: DocReader, address: string): ValueAt | undefined {
  const spot = locate(doc, address),
    element = spot === undefined ? undefined : doc.find(spot.block)
  if (
    spot === undefined ||
    element === undefined ||
    spot.drawing !== undefined ||
    !/^w:(p|tbl|tc|footnote)$/.test(element.name)
  )
    return undefined
  const place = doc.placeOf(spot.block),
    mark = markOf(doc, place),
    { words } = spot,
    whole = element.name === 'w:p' ? doc.inline(element).text : ''
  const rows =
    element.name === 'w:tbl'
      ? tableRows(doc, element)
      : [[words === undefined ? textOfBlock(doc, element) : whole.slice(words.from, words.to)]]
  if (mark === undefined) return undefined
  return {
    mark,
    at:
      doc.addressOf(doc.anchorFor(address) ?? Schema.decodeUnknownSync(UserText)(spot.block)) ??
      describe(doc, spot.block, element),
    format: undefined,
    rows: rows.map((row) => row.map(asValue)),
    shown: rows,
    old: doc.margin.links.some((l) => l.state !== 'current' && isIn(doc, l, place)),
  }
}
