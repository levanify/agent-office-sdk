import { databaseError, queries } from './postgres.ts'
import { postgres } from './open-pool.ts'

interface Answer { readonly rows: readonly unknown[]; readonly rowCount: number | null }
export interface Connected { readonly query: (text: string | { readonly text: string; readonly values: readonly unknown[] }) => Promise<Answer> }

export async function withClient<T>(address: string, run: (client: Connected) => Promise<T>): Promise<T> {
  const pool = postgres(address, 'maintenance', 1)
  try {
    const client = await pool.reserve().catch(databaseError)
    try { return await run(queries(client)) } finally { await client.close() }
  } finally { await pool.close() }
}
export const onceConnected = <T>(owner: string, run: (client: Connected) => Promise<T>, level: 'read committed' | 'repeatable read' = 'read committed'): Promise<T> => withClient(owner, async (client) => {
  await client.query(`begin isolation level ${level}`)
  const result = await run(client)
  await client.query('commit')
  return result
})
