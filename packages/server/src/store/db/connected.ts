import { Pool, type PoolClient } from 'pg'

export async function onceConnected<T>(owner: string, run: (client: PoolClient) => Promise<T>, level: 'read committed' | 'repeatable read' = 'read committed'): Promise<T> {
  const pool = new Pool({ connectionString: owner, max: 1 }), client = await pool.connect()
  try {
    await client.query(`begin isolation level ${level}`)
    const result = await run(client)
    await client.query('commit')
    return result
  } finally { client.release(true); await pool.end() }
}
