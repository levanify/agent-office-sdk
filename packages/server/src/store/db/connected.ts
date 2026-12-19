import type { PoolClient } from 'pg'
import { openPool } from './open-pool.ts'

interface Answer { readonly rows: readonly unknown[]; readonly rowCount: number | null }
export interface Connected { readonly query: (text: string | { readonly text: string; readonly values: readonly unknown[] }) => Promise<Answer> }

const saidByTheNextQuery = (): void => undefined
export async function withClient<T>(address: string, run: (client: PoolClient) => Promise<T>): Promise<T> {
  const pool = openPool({ connectionString: address, max: 1 }, saidByTheNextQuery)
  try {
    const client = await pool.connect()
    try { return await run(client) } finally { client.release(true) }
  } finally { await pool.end() }
}
export const onceConnected = <T>(owner: string, run: (client: Connected) => Promise<T>, level: 'read committed' | 'repeatable read' = 'read committed'): Promise<T> => withClient(owner, async (client) => {
  await client.query(`begin isolation level ${level}`)
  const result = await run(client)
  await client.query('commit')
  return result
})
