import { Effect } from 'effect'
import { postgres } from './open-pool.ts'
import { asked, queries } from './postgres.ts'
import type { DatabaseError } from './trouble.ts'

interface Answer {
  readonly rows: readonly unknown[]
  readonly rowCount: number | null
}
export interface Connected {
  readonly query: (
    text: string | { readonly text: string; readonly values: readonly unknown[] },
  ) => Effect.Effect<Answer, DatabaseError>
}

export const withClient = <T, E>(
  address: string,
  run: (client: Connected) => Effect.Effect<T, E>,
): Effect.Effect<T, E | DatabaseError> =>
  Effect.acquireUseRelease(
    Effect.sync(() => postgres(address, 'maintenance', 1)),
    (pool) =>
      Effect.acquireUseRelease(
        asked(() => pool.reserve()),
        (client) => run(queries(client)),
        (client) => asked(async () => client.close()),
      ),
    (pool) => asked(() => pool.close()),
  )
export const onceConnected = <T, E>(
  owner: string,
  run: (client: Connected) => Effect.Effect<T, E>,
  level: 'read committed' | 'repeatable read' = 'read committed',
): Effect.Effect<T, E | DatabaseError> =>
  withClient(owner, (client) =>
    Effect.gen(function* () {
      yield* client.query(`begin isolation level ${level}`)
      const result = yield* run(client)
      yield* client.query('commit')
      return result
    }),
  )
