import type { PastChange } from '../connection/papers.ts'

export interface HistoryGroup { readonly key: string; readonly request: string | undefined; readonly changes: readonly PastChange[]; readonly by: string; readonly via: string | undefined; readonly at: string; readonly from: number; readonly to: number; readonly says: string }

export const isByAgent = (via: string | undefined): boolean => via === 'agent' || via === 'application'
export const canTakeBack = ({ edited = true }: PastChange): boolean => edited
const soon = 10 * 60_000
const together = (later: PastChange, earlier: PastChange): boolean => {
  if (later.by !== earlier.by || later.via !== earlier.via) return false
  if (later.via !== undefined && later.via !== 'web') return later.request !== undefined && later.request === earlier.request
  return new Date(later.at).getTime() - new Date(earlier.at).getTime() < soon
}
const editName = /^[a-z]+(?:[A-Z][a-z]*)*(?= |$)/
const tookBack = 'Took back: '
export function wordsOf(says: string | undefined): string {
  if (says === undefined || says === '') return 'Changed this file'
  if (says.startsWith(`${tookBack}${tookBack}`)) return `Put back: ${wordsOf(says.slice(2 * tookBack.length))}`
  if (says.startsWith(tookBack)) return `${tookBack}${wordsOf(says.slice(tookBack.length))}`
  if (!editName.test(says)) return says
  const words = says.split('; ').map((part) => part.replace(editName, (name) => name.replace(/[A-Z]/g, (letter) => ` ${letter.toLowerCase()}`))).join('; ')
  return `${words.slice(0, 1).toUpperCase()}${words.slice(1)}`
}
type Decision = NonNullable<PastChange['decisions']>[number]
const handedOver = ({ handedOverBy }: Decision): string => handedOverBy === undefined ? '' : `. Handed over by ${handedOverBy}`
export function decisionsIn(all: readonly Decision[]): readonly string[] {
  const chosen = all.filter(({ choices }) => choices.length > 1), places = new Set(chosen.map(({ place }) => place)), seen = all.filter(({ place }) => !places.has(place)), who = new Map(seen.map((one) => [`${one.by}${handedOver(one)}`, one]))
  return [
    ...chosen.map((one) => `${one.place}: ${one.by} ${one.choice === 'main' ? 'kept what was in the file' : one.choice === 'both' ? 'took both together' : 'took the draft'}${one.why === undefined ? '' : `, because: ${one.why}`}${handedOver(one)}`),
    ...[...who].map(([key, one]) => { const count = seen.filter((other) => `${other.by}${handedOver(other)}` === key).length; return `${one.by} looked at ${count === 1 ? one.place : `${count}${chosen.length === 0 ? '' : ' more'} places`} and went on${handedOver(one)}` }),
  ]
}
function groupOf(changes: readonly PastChange[]): HistoryGroup | undefined {
  const newest = changes[0], oldest = changes.at(-1)
  if (newest === undefined || oldest === undefined) return undefined
  const said = [...new Set(changes.map((change) => wordsOf(change.says)))], [first = '', ...rest] = said
  const whole = isByAgent(newest.via) ? newest.request : undefined
  return { key: newest.id, request: whole, changes, by: newest.by, via: newest.via, at: newest.at, from: oldest.revision - 1, to: newest.revision, says: rest.length === 0 ? first : `${first}, and ${rest.length} more` }
}
export function grouped(changes: readonly PastChange[]): readonly HistoryGroup[] {
  let groups: readonly (readonly PastChange[])[] = []
  for (const change of changes) {
    const open = groups.at(-1), last = open?.at(-1)
    groups = open !== undefined && last !== undefined && last.revision === change.revision + 1 && together(last, change) ? [...groups.slice(0, -1), [...open, change]] : [...groups, [change]]
  }
  return groups.map(groupOf).filter((group) => group !== undefined)
}
