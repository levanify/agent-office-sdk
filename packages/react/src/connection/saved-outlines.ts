import { Effect } from 'effect'
import type { Scope, Shelf } from './resource.ts'
import type { Part } from './papers.ts'
import type { Wire } from './wire.ts'
import { Failure } from './failure.ts'

export interface Page {
  readonly entries: readonly Part[]
  readonly next: string | undefined
}
export function savedOutlines(wire: Wire, scope: Scope): Shelf<Page> {
  return scope.shelf<Page>((key) =>
    Effect.gen(function* () {
      const [id = '', version, ...cursor] = key.split(' ')
      const revision = Number(version)
      const after = cursor.join(' ')
      const reply = yield* wire.calls.act('fetch', {
        id,
        what: 'outline',
        revision,
        limit: 100,
        ...(after === '' ? {} : { after }),
      })
      if (reply.revision !== revision || reply.outline === undefined || reply.next === after)
        return yield* Effect.fail(
          new Failure({
            reason: 'changed_since',
            message: 'The saved outline is unavailable. Open the history again',
          }),
        )
      return { entries: reply.outline, next: reply.next }
    }),
  )
}
