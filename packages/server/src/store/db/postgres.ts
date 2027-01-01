import { Effect } from 'effect'
import { DatabaseError as Refused, type ClientBase, type QueryResult } from 'pg'
import type { Connected } from './connected.ts'
import { codeOf, DatabaseError, wordsOf } from './trouble.ts'

export const databaseError = (error: unknown): DatabaseError =>
  new DatabaseError({
    message: wordsOf(error),
    code: codeOf(error),
    ...(error instanceof Refused && error.constraint !== undefined ? { constraint: error.constraint } : {}),
    cause: error,
  })
export const asked = <T>(ask: (signal: AbortSignal) => PromiseLike<T>): Effect.Effect<T, DatabaseError> =>
  Effect.tryPromise({ try: ask, catch: databaseError })

const lastOf = (result: QueryResult | readonly QueryResult[]): QueryResult | undefined =>
  'rows' in result ? result : result.at(-1)
export const queries = (client: Pick<ClientBase, 'query'>): Connected => ({
  query(program) {
    const { text, values } = typeof program === 'string' ? { text: program, values: [] } : program
    return asked(() => client.query({ text, values: [...values] })).pipe(
      Effect.map((result) => {
        const last = lastOf(result)
        return { rows: last?.rows ?? [], rowCount: last?.rowCount ?? null }
      }),
    )
  },
})
