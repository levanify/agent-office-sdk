import { Schema } from 'effect'
import { Amount, placeFrom, UserText, type LinkedRange, type LinkedValue } from '@office/core'
import { bodyIn } from '../model/shape-body.ts'
import { anchorOf, findPlace } from '../model/address.ts'
import type { DeckReader } from '../model/deck.ts'
import { markStretch } from '../model/link-fields.ts'
import { bodyText } from '../model/text-body.ts'
import { markOf } from './marks.ts'
import { tableRows } from './shape-words.ts'

export type ValueAt = Omit<LinkedRange, 'artifact' | 'address' | 'revision'>
const asValue = (text: string): LinkedValue => {
  const said = text.trim()
  return said === ''
    ? { kind: 'missing' }
    : /^-?\d+(\.\d+)?$/.test(said)
      ? { kind: 'number', number: Schema.decodeUnknownSync(Amount)(Number(said)) }
      : { kind: 'text', text: Schema.decodeUnknownSync(UserText)(text) }
}
export function valueAt(deck: DeckReader, address: string): ValueAt | undefined {
  const at = findPlace(deck, address),
    shape = at?.shape
  if (at === undefined || shape === undefined) return undefined
  const here = anchorOf(at),
    mark = markOf(deck, placeFrom(here)),
    body = bodyIn(shape, at.cell),
    stretch = at.mark === undefined || body === undefined ? undefined : markStretch(body, at.mark)
  const rows =
    shape.kind === 'table' && at.cell === undefined
      ? tableRows(shape)
      : body === undefined
        ? undefined
        : [[stretch === undefined ? bodyText(body) : bodyText(body).slice(stretch.from, stretch.to)]]
  if (mark === undefined || rows === undefined) return undefined
  return {
    mark,
    at: deck.addressOf(here) ?? address,
    format: undefined,
    rows: rows.map((row) => row.map(asValue)),
    shown: rows,
    old: deck.margin.links.some((l) => (l.at === here || l.at.startsWith(`${here}/`)) && l.state !== 'current'),
  }
}
