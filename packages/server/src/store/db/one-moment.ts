import type { DatabaseTrouble } from './trouble.ts'
import { Effect, Schema } from 'effect'
import { date } from '@office/core'
import { withClient } from './connected.ts'

const Path = Schema.Struct({ path: Schema.String }),
  Now = Schema.Struct({ snapshot: Schema.String, generation: Schema.String, at: date }),
  Later = Schema.Struct({ hasSources: Schema.Boolean, hasCopies: Schema.Boolean })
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
      const now = Schema.decodeUnknownSync(Now)(
        (yield* client.query('select pg_export_snapshot() as snapshot, generation, now() as at from installation'))
          .rows[0],
      )
      const { hasSources, hasCopies } = Schema.decodeUnknownSync(Later)(
        (yield* client.query(
          `select to_regclass('source_file') is not null as "hasSources", to_regclass('given_copy') is not null as "hasCopies"`,
        )).rows[0],
      )
      const { rows } = yield* client.query(
        `select path from snapshot union select path from export union select path from upload where path is not null union select original from artifact where original is not null${hasSources ? ' union select path from source_file' : ''}${hasCopies ? ' union select path from given_copy' : ''}`,
      )
      return yield* run({ ...now, paths: rows.map((r) => Schema.decodeUnknownSync(Path)(r).path) })
    }),
  )
