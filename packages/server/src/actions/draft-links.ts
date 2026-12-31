import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { saysTheSame } from '@office/draw'
import { restOf } from '../access/still-stands.ts'
import {
  addedParts,
  existingParts,
  protectedParts,
  whoCannot,
  type Crossing,
  type WasConfirmed,
} from '../artifacts/crossing.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { artifact } from '../store/artifact.ts'
import type { Confirmed, DraftRow } from '../store/draft.ts'
import { sharing } from '../store/together/sharing.ts'
import type { Call } from './handler.ts'

export const confirmParts = Effect.fn('confirmParts')(function* (
  work: Work,
  call: Call,
  opened: Opened,
  before: ReadonlySet<string>,
  stage: 'review' | 'merge',
): Effect.fn.Return<readonly Confirmed[] | Refusal, Trouble> {
  const added = addedParts(opened, before)
  const items = yield* protectedParts(work, opened, added)
  if (isRefusal(items)) return items
  if (items.length > 0)
    call.confirmations.ask({
      says:
        stage === 'review'
          ? `Send a draft of "${opened.row.title}" with protected content for review`
          : `Merge protected content into "${opened.row.title}"`,
      items,
      belongsTo: opened.row.id,
      rests: [restOf(opened)],
    })
  return together([
    ...added.flatMap((part) => (part.from === undefined ? [] : [{ source: part.from, people: [] }])),
    ...items.flatMap((item) => item.files.map((source) => ({ source, people: item.exactly.people }))),
  ])
})
export const together = (all: readonly Confirmed[]): readonly Confirmed[] =>
  [...Map.groupBy(all, (c) => c.source)].map(([source, its]) => ({
    source,
    people: [...new Set(its.flatMap((c) => c.people))],
  }))
const isCovered = (all: readonly Confirmed[], source: string, people: readonly string[]): boolean => {
  const named = new Set(all.filter((c) => c.source === source).flatMap((c) => c.people))
  return people.every((p) => named.has(p))
}
export function confirmedIn({ state, allowed }: DraftRow, branch: Opened): WasConfirmed {
  const sent = new Map(branch.held.file.links().map((l) => [l.id, l]))
  return (source, person, link) => {
    const its = link === undefined ? undefined : sent.get(link.id)
    return (
      state === 'review' &&
      link !== undefined &&
      its?.artifact === source &&
      its.shown === link.shown &&
      saysTheSame(its.mark, link.mark) &&
      isCovered(allowed, source, [person])
    )
  }
}
export const draftLinks = Effect.fn('draftLinks')(function* (
  work: Work,
  call: Call,
  main: Opened,
  branch: Opened,
  sentBefore: readonly Confirmed[],
): Effect.fn.Return<readonly Confirmed[] | Refusal, Trouble> {
  const parts = yield* confirmParts(work, call, branch, existingParts(main), 'review')
  if (isRefusal(parts)) return parts
  const had = new Set(main.held.file.links().map((l) => `${l.id} ${l.artifact} ${l.mark}`))
  const items: Crossing[] = [],
    confirmed = new Map<string, readonly string[]>()
  for (const { id, artifact: source, address, shownAt, shown, mark } of branch.held.file.links()) {
    if (had.has(`${id} ${source} ${mark}`)) continue
    const people = yield* work.tx.all(sharing.cannotRead, { artifact: main.row.id, source, role: 1 })
    confirmed.set(
      source,
      people.map((p) => p.id),
    )
    if (
      isCovered(
        sentBefore,
        source,
        people.map((p) => p.id),
      )
    )
      continue
    const its = yield* work.tx.one(artifact.one, { id: source })
    if (its === undefined || its.role === null || (its.restricted && its.role < 4))
      return refuse(
        'not_allowed',
        `The draft shows a number at ${shownAt} from a file whose owner has to agree to this`,
      )
    items.push({
      name: `${shownAt}: ${shown}`,
      detail: `From ${address} in "${its.title}". ${yield* whoCannot(
        work,
        main,
        source,
        people.map((p) => p.name),
      )}`,
      files: [source],
      exactly: { mark, people: people.map((p) => p.id).toSorted() },
    })
  }
  if (items.length > 0)
    call.confirmations.ask({
      says: `Send a draft of "${main.row.title}" for review that shows numbers from another file`,
      items,
      belongsTo: main.row.id,
      rests: [restOf(main)],
    })
  return [...parts, ...[...confirmed].map(([source, people]) => ({ source, people }))]
})
