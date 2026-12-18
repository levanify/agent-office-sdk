import { isRefusal, type Refusal } from '@office/core'
import { partsFromElsewhere, unconfirmed, type Crossing } from '../artifacts/crossing.ts'
import { NeedsPerson, type Opened, type Work } from '../artifacts/keeper.ts'
import { link } from '../store/link.ts'
import { printOfContent } from '../store/together/transaction.ts'
import type { Call } from './handler.ts'

export function askPerson(call: Call, says: string, items: readonly Crossing[], belongsTo: unknown): void {
  const based = printOfContent({ says, items, belongsTo })
  if (call.approved?.based !== based) throw new NeedsPerson({ says, items }, based)
}
export const placedLinks = async (work: Work, id: string): Promise<ReadonlyMap<string, string>> => new Map((await work.tx.all(link.into, { artifact: id })).map((l) => [l.place, `${l.source_id} ${l.mark}`]))
export async function confirmNumbers(work: Work, call: Call, opened: Opened, before: ReadonlyMap<string, string>): Promise<Refusal | undefined> {
  const now = await placedLinks(work, opened.row.id), fresh = new Set([...now].filter(([place, its]) => before.get(place) !== its).map(([place]) => place))
  if (fresh.size === 0) return undefined
  const items = await unconfirmed(work, opened, fresh)
  if (isRefusal(items)) return items
  if (items.length > 0) askPerson(call, `Show numbers from another file in "${opened.row.title}" to people who cannot open that file`, items, opened.held.revision)
  return undefined
}
export async function newReadersSee(work: Work, opened: Opened, people: ReadonlySet<string>): Promise<readonly Crossing[] | Refusal> {
  const numbers = await unconfirmed(work, opened, undefined, people), parts = isRefusal(numbers) ? numbers : await partsFromElsewhere(work, opened, people)
  return isRefusal(numbers) ? numbers : isRefusal(parts) ? parts : [...numbers, ...parts]
}
