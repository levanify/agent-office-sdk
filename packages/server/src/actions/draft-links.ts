import { refuse, type Refusal } from '@office/core'
import { saysTheSame } from '@office/draw'
import { restOf } from '../access/still-stands.ts'
import { whoCannot, type Crossing, type WasConfirmed } from '../artifacts/crossing.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { artifact } from '../store/artifact.ts'
import type { Confirmed, DraftRow } from '../store/draft.ts'
import { sharing } from '../store/together/sharing.ts'
import type { Call } from './handler.ts'

interface Brought { readonly source: string; readonly name: string; readonly detail: string; readonly needs: 'to open it' | 'to own it'; readonly where: string; readonly mark?: string }
function broughtBy({ held: main, row }: Opened, { held: branch }: Opened): readonly Brought[] {
  const had = new Set(main.file.links().map((l) => `${l.id} ${l.artifact} ${l.mark}`)), were = new Set(main.file.guarded().map((g) => `${g.what} ${g.place} ${g.from ?? ''}`))
  return [
    ...branch.file.links().filter((l) => !had.has(`${l.id} ${l.artifact} ${l.mark}`)).map((l): Brought => ({ source: l.artifact, name: `${l.shownAt}: ${l.shown}`, detail: `From ${l.address} in`, needs: 'to open it', where: `a number at ${l.shownAt}`, mark: l.mark })),
    ...branch.file.guarded().flatMap((g): readonly Brought[] => (g.from === undefined || g.from === row.id || were.has(`${g.what} ${g.place} ${g.from}`) ? [] : [{ source: g.from, name: `The ${g.what} at ${g.place}`, detail: 'First written in', needs: 'to own it', where: `the ${g.what} at ${g.place}` }])),
  ]
}
export const together = (all: readonly Confirmed[]): readonly Confirmed[] => [...Map.groupBy(all, (c) => c.source)].map(([source, its]) => ({ source, people: [...new Set(its.flatMap((c) => c.people))] }))
const isCovered = (all: readonly Confirmed[], source: string, people: readonly string[]): boolean => { const named = new Set(all.filter((c) => c.source === source).flatMap((c) => c.people)); return people.every((p) => named.has(p)) }
export function confirmedIn({ state, allowed }: DraftRow, branch: Opened): WasConfirmed {
  const sent = new Map(branch.held.file.links().map((l) => [l.id, l]))
  return (source, person, link) => {
    const its = link === undefined ? undefined : sent.get(link.id)
    return state === 'review' && link !== undefined && its?.artifact === source && its.shown === link.shown && saysTheSame(its.mark, link.mark) && isCovered(allowed, source, [person])
  }
}
export async function draftLinks(work: Work, call: Call, main: Opened, branch: Opened, sentBefore: readonly Confirmed[]): Promise<readonly Confirmed[] | Refusal> {
  const items: Crossing[] = [], confirmed = new Map<string, readonly string[]>()
  for (const { source, name, detail, needs, where, mark } of broughtBy(main, branch)) {
    const people = await work.tx.all(sharing.cannotRead, { artifact: main.row.id, source, role: 1 })
    confirmed.set(source, people.map((p) => p.id))
    if (isCovered(sentBefore, source, people.map((p) => p.id))) continue
    const its = await work.tx.one(artifact.one, { id: source })
    if (its === undefined || its.role === null || ((its.restricted || needs === 'to own it') && its.role < 4)) return refuse('not_allowed', `The draft shows ${where} from a file whose owner has to agree to this`)
    items.push({ name, detail: `${detail} "${its.title}". ${await whoCannot(work, main, source, people.map((p) => p.name))}`, files: [source], exactly: { ...(mark === undefined ? {} : { mark }), people: people.map((p) => p.id).toSorted() } })
  }
  if (items.length > 0) call.confirmations.ask({ says: `Send a draft of "${main.row.title}" for review that shows numbers from another file`, items, belongsTo: main.row.id, rests: [restOf(main)] })
  return [...confirmed].map(([source, people]) => ({ source, people }))
}
