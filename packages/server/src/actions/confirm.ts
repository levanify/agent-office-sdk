import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { partsFromElsewhere, unconfirmed, type Crossing, type WasConfirmed } from '../artifacts/crossing.ts'
import { needs } from '../access/roles.ts'
import { restOf } from '../access/still-stands.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { link } from '../store/link.ts'
import type { Call } from './handler.ts'

export interface LinkBefore {
  readonly says: string
  readonly shown: string | undefined
}
export const placedLinks = Effect.fn('placedLinks')(function* (
  work: Work,
  { row, held }: Opened,
): Effect.fn.Return<ReadonlyMap<string, LinkBefore>, Trouble> {
  const all = yield* work.tx.all(link.into, { artifact: row.id }),
    shown = new Map(all.length === 0 ? [] : held.file.links().map((l) => [l.id, l.shown]))
  return new Map(all.map((l) => [l.link_id, { says: `${l.source_id} ${l.mark}`, shown: shown.get(l.link_id) }]))
})
export const confirmNumbers = Effect.fn('confirmNumbers')(function* (
  work: Work,
  call: Call,
  opened: Opened,
  before: ReadonlyMap<string, LinkBefore>,
  wasConfirmed?: WasConfirmed,
): Effect.fn.Return<Refusal | undefined, Trouble> {
  const now = yield* placedLinks(work, opened),
    fresh = new Map(
      [...now].filter(([id, { says }]) => before.get(id)?.says !== says).map(([id]) => [id, before.get(id)?.shown]),
    )
  if (fresh.size === 0) return undefined
  const items = yield* unconfirmed(work, opened, fresh, undefined, wasConfirmed)
  if (isRefusal(items)) return items
  if (items.length > 0)
    call.confirmations.ask({
      says: `Show numbers from another file in "${opened.row.title}" to people who cannot open that file`,
      items,
      belongsTo: opened.row.id,
      rests: [restOf(opened)],
    })
  return undefined
})
export const endsSignature =
  (call: Call) =>
  (opened: Opened): Refusal | undefined => {
    if (needs(opened.role, 'editor') !== undefined)
      return refuse(
        'not_allowed',
        'This file is digitally signed, and any change ends the signature. Only somebody with the role editor can do that',
      )
    call.confirmations.ask({
      says: `Change "${opened.row.title}", which is digitally signed. The change ends the signature, and nobody here can bring it back`,
      items: [
        { name: opened.row.title, detail: 'The file as it was uploaded can still be downloaded, with its signature' },
      ],
      belongsTo: opened.row.id,
      rests: [restOf(opened)],
    })
    return undefined
  }
export const newReadersSee = Effect.fn('newReadersSee')(function* (
  work: Work,
  opened: Opened,
  people: ReadonlySet<string>,
): Effect.fn.Return<readonly Crossing[] | Refusal, Trouble> {
  const numbers = yield* unconfirmed(work, opened, undefined, people),
    parts = isRefusal(numbers) ? numbers : yield* partsFromElsewhere(work, opened, people)
  return isRefusal(numbers) ? numbers : isRefusal(parts) ? parts : [...numbers, ...parts]
})
