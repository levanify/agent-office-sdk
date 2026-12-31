import { Effect, Schema } from 'effect'
import { ownData } from '@office/core'
import type { Connected } from './connected.ts'
import { DatabaseError } from './trouble.ts'

const Coded = Schema.Struct({ code: Schema.String })
const codeOf = (error: unknown): string => (Schema.is(Coded)(error) ? error.code : '')
export const databaseError = (error: unknown): DatabaseError =>
  error instanceof Bun.SQL.PostgresError && error.errno !== undefined
    ? new DatabaseError({ message: error.message, code: error.errno, constraint: error.constraint, cause: error })
    : new DatabaseError({
        message: error instanceof Error ? error.message : String(error),
        code: codeOf(error),
        cause: error,
      })
export const asked = <T>(ask: (signal: AbortSignal) => PromiseLike<T>): Effect.Effect<T, DatabaseError> =>
  Effect.tryPromise({ try: ask, catch: databaseError })

const readCount = ownData(Schema.optional(Schema.Natural))
export const queries = (client: Bun.SQL): Connected => ({
  query(program) {
    const { text, values } = typeof program === 'string' ? { text: program, values: [] } : program
    return asked(() => {
      const statement = client.unsafe<unknown[]>(text, [...values])
      return values.length === 0 ? statement.simple() : statement
    }).pipe(
      Effect.map((result) => ({
        rows: result,
        rowCount: readCount(result.count) ?? null,
      })),
    )
  },
})
