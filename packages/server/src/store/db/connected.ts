import { Pool } from 'pg'

interface Answer { readonly rows: readonly unknown[]; readonly rowCount: number | null }
export interface Connected { readonly query: (text: string | { readonly text: string; readonly values: readonly unknown[] }) => Promise<Answer> }

export async function onceConnected<T>(owner: string, run: (client: Connected) => Promise<T>, level: 'read committed' | 'repeatable read' = 'read committed'): Promise<T> {
  const pool = new Pool({ connectionString: owner, max: 1 }), client = await pool.connect()
  try {
    await client.query(`begin isolation level ${level}`)
    const result = await run(client)
    await client.query('commit')
    return result
  } finally { client.release(true); await pool.end() }
}
