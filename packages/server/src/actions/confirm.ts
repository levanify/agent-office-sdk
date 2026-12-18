import { isRefusal, type Refusal } from '@office/core'
import { partsFromElsewhere, unconfirmed, type Crossing } from '../artifacts/crossing.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { link } from '../store/link.ts'
import type { Call } from './handler.ts'

export const placedLinks = async (work: Work, id: string): Promise<ReadonlyMap<string, string>> => new Map((await work.tx.all(link.into, { artifact: id })).map((l) => [l.link_id, `${l.source_id} ${l.mark}`]))
export async function confirmNumbers(work: Work, call: Call, opened: Opened, before: ReadonlyMap<string, string>): Promise<Refusal | undefined> {
  const now = await placedLinks(work, opened.row.id), fresh = new Set([...now].filter(([id, its]) => before.get(id) !== its).map(([id]) => id))
  if (fresh.size === 0) return undefined
  const items = await unconfirmed(work, opened, fresh)
  if (isRefusal(items)) return items
  if (items.length > 0) call.confirmations.ask({ says: `Show numbers from another file in "${opened.row.title}" to people who cannot open that file`, items, belongsTo: opened.row.id })
  return undefined
}
export async function newReadersSee(work: Work, opened: Opened, people: ReadonlySet<string>): Promise<readonly Crossing[] | Refusal> {
  const numbers = await unconfirmed(work, opened, undefined, people), parts = isRefusal(numbers) ? numbers : await partsFromElsewhere(work, opened, people)
  return isRefusal(numbers) ? numbers : isRefusal(parts) ? parts : [...numbers, ...parts]
}
