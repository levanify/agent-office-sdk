import { Effect } from 'effect'
import type { Trouble } from '../artifacts/trouble.ts'
import { actions, isRefusal, refuse } from '@office/core'
import { locate } from '../access/location.ts'
import type { Opened, Work } from '../artifacts/keeper.ts'
import { change as changes } from '../store/change.ts'
import { addressOfFile, addressToReview } from './address.ts'
import { carry, type Carried } from './handler.ts'
import { branchOf } from './which-draft.ts'

const lastChanged = Effect.fn('lastChanged')(function* (
  work: Work,
  { row, held }: Opened,
  request: string,
): Effect.fn.Return<string | undefined, Trouble> {
  const last = (yield* work.tx.all(changes.ofRequest, { request })).findLast((c) => c.artifact_id === row.id)
  if (last === undefined) return undefined
  yield* work.reach(held, last.revision - 1)
  const its = held.after(last.revision - 1).find((c) => c.revision === last.revision),
    { places } = its === undefined ? { places: [] } : held.file.changed(its.recorded, { read: new Set(), most })
  return (places.find((p) => p.wrote === true) ?? places[0])?.shownAt
})
const most = 40
interface Input {
  readonly id: string
  readonly place?: string | undefined
  readonly draft?: string | undefined
}
export const open = (): Carried =>
  carry(actions.open, {
    wants: (input: Input) =>
      input.id.startsWith('a_') && input.draft === undefined
        ? [{ artifact: input.id, branch: 'main', how: 'look' as const }]
        : [],
    run: (work, call, input) =>
      Effect.gen(function* () {
        const branch = input.id.startsWith('d_') || input.draft !== undefined ? yield* branchOf(work, input) : 'main'
        if (isRefusal(branch)) return branch
        if (branch !== 'main')
          return input.place === undefined
            ? { body: { url: addressToReview(call.desk.origin, input.id, branch), draft: branch } }
            : refuse('unsupported', 'A draft opens as a whole. Leave out the place')
        if (!input.id.startsWith('a_')) {
          const there = yield* locate(work.tx, call.who, input.id, undefined)
          return isRefusal(there) ? there : { body: { url: addressOfFile(call.desk.origin, input.id, input.place) } }
        }
        const opened = yield* work.file(input.id),
          place =
            isRefusal(opened) || input.place !== undefined ? undefined : yield* lastChanged(work, opened, call.request)
        return isRefusal(opened)
          ? opened
          : {
              body: {
                url: addressOfFile(call.desk.origin, input.id, input.place ?? place),
                ...(place === undefined ? {} : { place }),
              },
            }
      }),
  })
