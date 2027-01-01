import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { isRefusal, type Refusal } from '@office/core'
import { artifact } from '../store/artifact.ts'
import { snapshot } from '../store/snapshot.ts'
import { firstEntries } from './entries.ts'
import type { Work } from './keeper.ts'
import { writeLinks } from './links.ts'
import { zonedNow } from './save.ts'
import { copySources } from './source-files.ts'
import type { Beginning, Begun } from './workbench.ts'

export interface Start extends Begun {
  readonly on: string
}
export const startOf = Effect.fn('startOf')(function* (
  work: Work,
  workspace: string,
  type: string,
  which: string,
  from: () => Effect.Effect<Beginning | Refusal, Trouble>,
): Effect.fn.Return<Start | Refusal, Trouble> {
  const now = yield* zonedNow(work, workspace),
    begun = yield* work.apart('begin', `${which} ${now.slice(0, 10)}`, () =>
      Effect.gen(function* () {
        const its = yield* from()
        return isRefusal(its) ? its : { takes: { type, from: its, now }, revision: 0 }
      }),
    )
  return isRefusal(begun) ? begun : { ...begun.made, on: now.slice(0, 10) }
})
export const begin = Effect.fn('begin')(function* (
  work: Work,
  id: string,
  { snapshot: bytes, entries, links, cites, signed, on }: Start,
  original: { readonly path: string; readonly name: string } | undefined,
): Effect.fn.Return<void, Trouble> {
  const path = yield* work.world.files.put(work.asking.organisation, id, bytes)
  yield* work.tx.tell(snapshot.add, { artifact: id, revision: 0, path, size: bytes.length })
  yield* work.tx.tell(artifact.began, {
    id,
    on: signed ? null : on,
    original: original?.path ?? null,
    name: original?.name ?? null,
    signature: signed ? 'holds' : 'none',
  })
  yield* writeLinks(work, id, links)
  yield* copySources(work, id, cites)
  yield* firstEntries(work, id, 0, entries)
})
