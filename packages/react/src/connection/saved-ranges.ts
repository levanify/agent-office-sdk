import { Effect } from 'effect'
import type { ReplyOf } from './calls.ts'
import { Failure } from './failure.ts'
import type { Scope, Shelf } from './resource.ts'
import type { Wire } from './wire.ts'

type Shown = NonNullable<ReplyOf<'fetch'>['cells']>[number][number]
export interface Range {
  readonly range: string
  readonly rows: readonly {
    readonly key: string
    readonly cells: readonly { readonly key: string; readonly shown: Shown }[]
  }[]
  readonly more: boolean
}
const columns = 12
export function savedRanges(wire: Wire, scope: Scope): Shelf<Range> {
  return scope.shelf<Range>((key) =>
    Effect.gen(function* () {
      const [id = '', version, ...parts] = key.split(' ')
      const revision = Number(version)
      const place = parts.join(' ')
      const reply = yield* wire.calls.act('fetch', {
        id,
        what: 'content',
        revision,
        ...(place === '' ? {} : { place }),
        limit: 20,
      })
      if (reply.revision !== revision || reply.range === undefined || reply.cells === undefined)
        return yield* Effect.fail(
          new Failure({
            reason: 'changed_since',
            message: 'The saved range is unavailable. Open the history again',
          }),
        )
      return {
        range: reply.range,
        rows: reply.cells.map((row, down) => ({
          key: `row ${down}`,
          cells: row.slice(0, columns).map((shown, across) => ({ key: `column ${across}`, shown })),
        })),
        more: reply.next !== undefined || reply.cells.some((row) => row.length > columns),
      }
    }),
  )
}
