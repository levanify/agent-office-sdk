import type { DatabaseTrouble } from './trouble.ts'
import { Effect, Schema } from 'effect'
import { date, ownData } from '@office/core'
import { withClient } from './connected.ts'

const Now = Schema.Struct({ snapshot: Schema.String, generation: Schema.String, at: date })
const readPath = ownData(Schema.Struct({ path: Schema.String })),
  readNow = ownData(Now),
  readLater = ownData(Schema.Struct({ hasSources: Schema.Boolean, hasCopies: Schema.Boolean }))
type AtThatTime = typeof Now.Type
export interface Moment extends AtThatTime {
  readonly paths: readonly string[]
}

export const atOneMoment = <T>(
  owner: string,
  run: (moment: Moment) => Effect.Effect<T, DatabaseTrouble>,
): Effect.Effect<T, DatabaseTrouble> =>
  withClient(owner, (client) =>
    Effect.gen(function* () {
      yield* client.query('begin isolation level repeatable read read only')
      const now = readNow(
        (yield* client.query('select pg_export_snapshot() as snapshot, generation, now() as at from installation'))
          .rows[0],
      )
      const { hasSources, hasCopies } = readLater(
        (yield* client.query(
          `select to_regclass('source_file') is not null as "hasSources", to_regclass('given_copy') is not null as "hasCopies"`,
        )).rows[0],
      )
      const { rows } = yield* client.query(
        `select path from snapshot union select path from export union select path from upload where path is not null union select original from artifact where original is not null${hasSources ? ' union select path from source_file' : ''}${hasCopies ? ' union select path from given_copy' : ''}`,
      )
      return yield* run({ ...now, paths: rows.map((r) => readPath(r).path) })
    }),
  )
