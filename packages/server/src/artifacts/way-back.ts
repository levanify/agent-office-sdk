import type { Trouble } from '../artifacts/trouble.ts'
import { Effect } from 'effect'
import { type Change, ChangeId, ownData, type Recorded, type StoredEdit } from '@office/core'
import { change } from '../store/change.ts'
import { unpacked, type HeldFile } from './held.ts'
import type { Work } from './keeper.ts'

export interface Past extends Pick<Change, 'id' | 'undoes'> {
  readonly recorded: Pick<Recorded, 'edits' | 'undo' | 'resultsBefore'>
}
const atOnce = 1_000,
  mostBefore = 5_000
const pastBetween = Effect.fn('pastBetween')(function* (
  work: Work,
  { artifact, branch }: HeldFile['key'],
  after: number,
  to: number,
): Effect.fn.Return<readonly Past[], Trouble> {
  const past: Past[] = []
  for (let from = after; from < to; from += atOnce) {
    for (const { id, undoes, recorded } of yield* work.tx.all(change.between, {
      artifact,
      branch,
      after: from,
      to: Math.min(to, from + atOnce),
    })) {
      const { edits, undo, resultsBefore } = unpacked(recorded)
      past.push({
        id: ownData(ChangeId)(id),
        undoes: undoes.map((u) => ownData(ChangeId)(u)),
        recorded: { edits, undo, resultsBefore },
      })
    }
  }
  return past
})
export const pastUpTo = Effect.fn('pastUpTo')(function* (
  work: Work,
  held: HeldFile,
  to: number,
): Effect.fn.Return<{ readonly past: readonly Past[]; readonly from: number }, Trouble> {
  let from = to,
    past = [
      ...(yield* pastBetween(work, held.key, to, Math.max(to, held.oldest))),
      ...held.after(Math.max(to, held.oldest)),
    ]
  for (;;) {
    const known = new Set<string>(past.map((c) => c.id)),
      before = yield* work.tx.all(change.find, { ids: past.flatMap((c) => c.undoes).filter((id) => !known.has(id)) }),
      first = Math.min(from, ...before.map((c) => c.revision - 1))
    if (first === from || to - first > mostBefore) return { past, from }
    past = [...(yield* pastBetween(work, held.key, first, from)), ...past]
    from = first
  }
})

interface Step {
  readonly to: number
  readonly edits: readonly StoredEdit[]
}
interface Reached {
  readonly cost: number
  readonly from: number | undefined
  readonly edits: readonly StoredEdit[]
}
function sameStateBefore(changes: readonly Past[], at: number): number | undefined {
  const undone = new Set<string>(changes[at]?.undoes),
    first = undone.size === 0 ? -1 : changes.findIndex((c) => undone.has(c.id)),
    between = changes.slice(Math.max(first, 0), at)
  const isWhole =
    first >= 0 &&
    undone.size === between.filter((c) => undone.has(c.id)).length &&
    between.every((c) => undone.has(c.id) || c.recorded.edits.length === 0)
  return isWhole ? first : undefined
}
function stepsBetween(changes: readonly Past[]): ReadonlyMap<number, readonly Step[]> {
  const steps = new Map<number, Step[]>(changes.map((_, i) => [i, []]))
  const add = (from: number, step: Step): void => {
    steps.set(from, [...(steps.get(from) ?? []), step])
  }
  for (const [i, { recorded }] of changes.entries()) {
    add(i + 1, { to: i, edits: recorded.undo })
    add(i, { to: i + 1, edits: recorded.edits })
    const same = sameStateBefore(changes, i)
    if (same === undefined) continue
    add(i + 1, { to: same, edits: [] })
    add(same, { to: i + 1, edits: [] })
  }
  return steps
}
export function wayBack(changes: readonly Past[], to: number): Effect.Effect<readonly StoredEdit[]> {
  const steps = stepsBetween(changes),
    reached = new Map<number, Reached>([[changes.length, { cost: 0, from: undefined, edits: [] }]]),
    open = new Set([changes.length]),
    costOf = (at: number): number => reached.get(at)?.cost ?? Infinity
  while (open.size > 0) {
    const at = [...open].reduce((best, next) => (costOf(next) < costOf(best) ? next : best))
    if (at === to) break
    open.delete(at)
    for (const step of steps.get(at) ?? []) {
      const cost = costOf(at) + step.edits.length
      if (cost >= costOf(step.to)) continue
      reached.set(step.to, { cost, from: at, edits: step.edits })
      open.add(step.to)
    }
  }
  const way: (readonly StoredEdit[])[] = []
  for (let at = reached.get(to); at !== undefined; at = at.from === undefined ? undefined : reached.get(at.from))
    way.push(at.edits)
  return way.length === 0
    ? Effect.die(new Error('There is no way back to an earlier version of this file'))
    : Effect.succeed(way.reverse().flat())
}
