import { Schema } from 'effect'
import { date } from '@office/core'
import { withClient } from './connected.ts'

const Path = Schema.Struct({ path: Schema.String }),
  Now = Schema.Struct({ snapshot: Schema.String, generation: Schema.String, at: date }),
  Later = Schema.Struct({ hasSources: Schema.Boolean, hasCopies: Schema.Boolean })
type AtThatTime = typeof Now.Type
export interface Moment extends AtThatTime {
  readonly paths: readonly string[]
}

export const atOneMoment = <T>(owner: string, run: (moment: Moment) => Promise<T>): Promise<T> =>
  withClient(owner, async (client) => {
    await client.query('begin isolation level repeatable read read only')
    const now = Schema.decodeUnknownSync(Now)(
      (await client.query('select pg_export_snapshot() as snapshot, generation, now() as at from installation'))
        .rows[0],
    )
    const { hasSources, hasCopies } = Schema.decodeUnknownSync(Later)(
      (
        await client.query(
          `select to_regclass('source_file') is not null as "hasSources", to_regclass('given_copy') is not null as "hasCopies"`,
        )
      ).rows[0],
    )
    const { rows } = await client.query(
      `select path from snapshot union select path from export union select path from upload where path is not null union select original from artifact where original is not null${hasSources ? ' union select path from source_file' : ''}${hasCopies ? ' union select path from given_copy' : ''}`,
    )
    return await run({ ...now, paths: rows.map((r) => Schema.decodeUnknownSync(Path)(r).path) })
  })
