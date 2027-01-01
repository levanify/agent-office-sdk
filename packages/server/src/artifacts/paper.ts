import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { change } from '../store/change.ts'
import { snapshot } from '../store/snapshot.ts'
import type { About, Work } from './keeper.ts'
import type { Paper } from './workbench.ts'

export const paperOf = Effect.fn('paperOf')(function* (
  work: Work,
  { row, draft }: About,
  revision: number = draft?.revision ?? row.revision,
): Effect.fn.Return<Paper, Trouble> {
  const { organisation } = work.asking,
    main = draft?.began_at ?? revision,
    base = { artifact: row.id, revision: main },
    from = yield* work.tx.one(snapshot.before, base)
  if (from === undefined) return yield* Effect.die(new Error(`${row.id} has no saved file`))
  const its = yield* work.tx.all(change.recorded, { artifact: row.id, branch: 'main', after: from.revision, to: main })
  const more =
      draft === undefined
        ? []
        : yield* work.tx.all(change.recorded, { artifact: row.id, branch: draft.draft_id, after: 0, to: revision }),
    changes = [...its, ...more].map((c) => c.recorded)
  if (changes.length !== main - from.revision + (draft === undefined ? 0 : revision))
    return yield* Effect.die(new Error(`The history of ${row.id} has a gap`))
  return {
    title: row.title,
    name: `${organisation}/${row.id}/${draft?.draft_id ?? 'main'}`,
    type: row.type,
    from: from.revision,
    revision,
    snapshot: yield* work.world.files.get(organisation, from.path),
    changes,
  }
})
