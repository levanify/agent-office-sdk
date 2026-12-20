import { z } from 'zod'
import type { Connected } from './connected.ts'

export function postgres(address: string, task: 'maintenance' | 'verification' | 'app' | 'door' | 'work', max: number, report?: (error: Error) => void): Bun.SQL {
  return new Bun.SQL(address, {
    adapter: 'postgres', max, idleTimeout: 10, connectionTimeout: 15, connection: { application_name: 'office-' + task },
    onclose(error) { if (error !== null && !('code' in error && error.code === 'ERR_POSTGRES_IDLE_TIMEOUT')) report?.(error) },
  })
}

export function databaseError(error: unknown): never {
  if (error instanceof Bun.SQL.PostgresError && error.errno !== undefined) throw Object.assign(new Error(error.message, { cause: error }), { code: error.errno })
  throw error
}

const rowCount = z.number().int().nonnegative().optional()
export function queries(client: Bun.SQL): Connected {
  return {
    async query(program) {
      const { text, values } = typeof program === 'string' ? { text: program, values: [] } : program
      const statement = client.unsafe<unknown[]>(text, [...values])
      const result = await (values.length === 0 ? statement.simple() : statement).catch(databaseError)
      return { rows: result, rowCount: rowCount.parse(result.count) ?? null }
    },
  }
}
