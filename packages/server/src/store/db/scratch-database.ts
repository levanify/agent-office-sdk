import type { DatabaseTrouble } from './trouble.ts'
import { randomBytes } from 'node:crypto'
import { Effect, Schema } from 'effect'
import { ownData } from '@office/core'
import { migrate, type OtherDatabase } from './migrate.ts'
import { asked, queries } from './postgres.ts'
import { openPool } from './open-pool.ts'
import type { Pool } from 'pg'

const Row = Schema.Record(Schema.String, Schema.Unknown),
  readRow = ownData(Row)
export interface ScratchDatabase {
  readonly owner: string
  readonly password: string
  readonly ask: (
    text: string,
    values?: readonly unknown[],
  ) => Effect.Effect<readonly (typeof Row.Type)[], DatabaseTrouble>
  readonly drop: Effect.Effect<void>
}
const closed = (pool: Pool): Effect.Effect<void> =>
  Effect.catchTag(
    asked(() => pool.end()),
    'DatabaseError',
    ({ cause }) => Effect.die(cause),
  )
export const scratchDatabase = Effect.fn('scratchDatabase')(function* (
  owner: string,
  password: string,
  report: (error: unknown) => void,
): Effect.fn.Return<ScratchDatabase, DatabaseTrouble | OtherDatabase> {
  const name = `test_${randomBytes(6).toString('hex')}`,
    address = new URL(owner)
  address.pathname = `/${name}`
  const general = openPool(owner, 'verification', 1, report)
  const remove = queries(general)
    .query(`drop database if exists ${name} with (force)`)
    .pipe(
      Effect.ensuring(closed(general)),
      Effect.asVoid,
      Effect.catchTag('DatabaseError', () => Effect.void),
    )
  yield* queries(general)
    .query(`create database ${name}`)
    .pipe(Effect.onError(() => closed(general)))
  yield* migrate(address.toString(), password).pipe(Effect.onError(() => remove))
  const pool = openPool(address.toString(), 'verification', 2, report),
    client = queries(pool)
  return {
    owner: address.toString(),
    password,
    ask: (text, values = []) => Effect.map(client.query({ text, values }), ({ rows }) => rows.map(readRow)),
    drop: Effect.ensuring(closed(pool), remove),
  }
})
