import { Effect } from 'effect'
import type { Scope, Shelf } from './resource.ts'
import type { PastChange } from './papers.ts'
import type { Wire } from './wire.ts'
import { Failure } from './failure.ts'

export interface Page {
  readonly changes: readonly PastChange[]
  readonly next: string | undefined
}
export function valuePages(wire: Wire, scope: Scope): Shelf<Page> {
  return scope.shelf<Page>((key) =>
    Effect.gen(function* () {
      const [id = '', version, after, ...parts] = key.split(' ')
      const revision = Number(version)
      const reply = yield* wire.calls.act('fetch', {
        id,
        what: 'history',
        place: parts.join(' '),
        revision,
        ...(after !== undefined && after !== '' ? { after } : {}),
        limit: 10,
      })
      if (
        reply.revision !== revision ||
        !reply.changes ||
        reply.changes.some((change) => change.cellChange === undefined)
      )
        return yield* Effect.fail(
          new Failure({
            reason: 'changed_since',
            message: 'Cell history is unavailable. Open the workbook history again',
          }),
        )
      return { changes: reply.changes, next: reply.next }
    }),
  )
}
