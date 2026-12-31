import { Schema } from 'effect'
import type { Connected } from './connected.ts'

export function databaseError(error: unknown): never {
  if (error instanceof Bun.SQL.PostgresError && error.errno !== undefined)
    throw Object.assign(new Error(error.message, { cause: error }), { code: error.errno, constraint: error.constraint })
  throw error
}

const rowCount = Schema.optional(Schema.Natural)
export function queries(client: Bun.SQL): Connected {
  return {
    async query(program) {
      const { text, values } = typeof program === 'string' ? { text: program, values: [] } : program
      const statement = client.unsafe<unknown[]>(text, [...values])
      const result = await (values.length === 0 ? statement.simple() : statement).catch(databaseError)
      return { rows: result, rowCount: Schema.decodeUnknownSync(rowCount)(result.count) ?? null }
    },
  }
}
