import { isRefusal, type Refusal } from '@office/core'
import { partsFromElsewhere, unconfirmed, type Crossing, type WasConfirmed } from '../artifacts/crossing.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { link } from '../store/link.ts'
import type { Call } from './handler.ts'

export interface LinkBefore { readonly says: string; readonly shown: string | undefined }
export async function placedLinks(work: Work, { row, held }: Opened): Promise<ReadonlyMap<string, LinkBefore>> {
  const all = await work.tx.all(link.into, { artifact: row.id }), shown = new Map(all.length === 0 ? [] : held.file.links().map((l) => [l.id, l.shown]))
  return new Map(all.map((l) => [l.link_id, { says: `${l.source_id} ${l.mark}`, shown: shown.get(l.link_id) }]))
}
export async function confirmNumbers(work: Work, call: Call, opened: Opened, before: ReadonlyMap<string, LinkBefore>, wasConfirmed?: WasConfirmed): Promise<Refusal | undefined> {
  const now = await placedLinks(work, opened), fresh = new Map([...now].filter(([id, { says }]) => before.get(id)?.says !== says).map(([id]) => [id, before.get(id)?.shown]))
  if (fresh.size === 0) return undefined
  const items = await unconfirmed(work, opened, fresh, undefined, wasConfirmed)
  if (isRefusal(items)) return items
  if (items.length > 0) call.confirmations.ask({ says: `Show numbers from another file in "${opened.row.title}" to people who cannot open that file`, items, belongsTo: opened.row.id })
  return undefined
}
export async function newReadersSee(work: Work, opened: Opened, people: ReadonlySet<string>): Promise<readonly Crossing[] | Refusal> {
  const numbers = await unconfirmed(work, opened, undefined, people), parts = isRefusal(numbers) ? numbers : await partsFromElsewhere(work, opened, people)
  return isRefusal(numbers) ? numbers : isRefusal(parts) ? parts : [...numbers, ...parts]
}
