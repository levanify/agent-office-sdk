import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, type Refusal } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { change } from '../store/change.ts'
import { agentFor, person } from '../store/person.ts'
import { unpacked } from './held.ts'
import type { About, Work } from './keeper.ts'
import { paperOf } from './paper.ts'
import { waysOf } from './trails.ts'
import type { Looked } from './who-wrote.ts'

export interface Typed {
  readonly by: string
  readonly when: string
  readonly from: string
}

const atOnce = 100,
  mostTimes = 20
export const typedBy = Effect.fn('typedBy')(function* (
  work: Work,
  about: About,
  revision: number,
  places: readonly string[],
): Effect.fn.Return<ReadonlyMap<string, Typed> | Refusal, Trouble> {
  const { row, draft } = about,
    all = new Map<string, Typed>(),
    branches =
      draft === undefined
        ? [{ branch: 'main', to: revision }]
        : [
            { branch: draft.draft_id, to: revision },
            { branch: 'main', to: draft.began_at },
          ]
  let looked: Looked = { found: {}, left: places.map((at) => ({ at, now: at })), undone: [] }
  for (const { branch, to } of branches) {
    for (let last = to, times = 0; last > 0 && looked.left.length > 0 && times < mostTimes; last -= atOnce, times++) {
      const after = Math.max(0, last - atOnce),
        rows = (yield* work.tx.all(change.between, { artifact: row.id, branch, after, to: last })).toReversed(),
        went = new Map(
          (yield* work.tx.all(change.went, { artifact: row.id, branch, after, to: last })).map((w) => [
            w.id,
            waysOf(w.went),
          ]),
        ),
        { left, undone } = looked
      const its = yield* work.apart('whoWrote', JSON.stringify([branch, last, left]), () =>
        Effect.gen(function* () {
          return {
            revision,
            takes: {
              of: yield* paperOf(work, about, revision),
              left,
              undone,
              newestFirst: rows.map(({ id, undoes, recorded }) => {
                const ways = went.get(id)
                return { id, undoes, touched: unpacked(recorded).touched, ...(ways === undefined ? {} : { ways }) }
              }),
            },
          }
        }),
      )
      if (isRefusal(its)) return its
      looked = its.made
      const names = new Map(
          (yield* work.tx.all(person.some, { ids: [...new Set(rows.map((r) => r.person_id))] })).map((p) => [
            p.id,
            p.name,
          ]),
        ),
        by = new Map(rows.map((r) => [r.id, r]))
      for (const [at, id] of Object.entries(looked.found)) {
        const r = by.get(id),
          name = r === undefined ? undefined : (names.get(r.person_id) ?? 'Someone')
        if (r !== undefined && name !== undefined) {
          const who = r.via === 'agent' ? agentFor('An agent', name) : name
          all.set(at, {
            by: who,
            when: r.at.toISOString(),
            from: `${r.via === 'merge' ? 'Came with a draft that was merged by' : 'Typed here by'} ${who}, without a source`,
          })
        }
      }
    }
  }
  const began = looked.left.length === 0 ? undefined : yield* work.tx.one(artifact.came, { id: row.id })
  if (began !== undefined && began.original_name !== null) {
    const { original_name: file, made_at: at, maker } = began,
      by = maker ?? 'Someone'
    for (const { at: place } of looked.left)
      all.set(place, {
        by,
        when: at.toISOString(),
        from: `In the file "${file}" that ${by} uploaded, without a source. We cannot know who typed it`,
      })
  }
  return all
})
