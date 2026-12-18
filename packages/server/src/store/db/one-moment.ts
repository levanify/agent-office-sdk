import { Pool } from 'pg'
import { z } from 'zod'

const Path = z.object({ path: z.string() }), Now = z.object({ snapshot: z.string(), generation: z.string(), at: z.date() })
export interface Moment extends z.infer<typeof Now> { readonly paths: readonly string[] }

export async function atOneMoment<T>(owner: string, run: (moment: Moment) => Promise<T>): Promise<T> {
  const pool = new Pool({ connectionString: owner, max: 1 }), client = await pool.connect()
  try {
    await client.query('begin isolation level repeatable read read only')
    const now = Now.parse((await client.query('select pg_export_snapshot() as snapshot, generation, now() as at from installation')).rows[0])
    const has = async (table: string): Promise<boolean> => z.object({ there: z.boolean() }).parse((await client.query('select to_regclass($1) is not null as there', [table])).rows[0]).there, hasSources = await has('source_file'), hasCopies = await has('given_copy')
    const { rows } = await client.query(`select path from snapshot union select path from export union select path from upload where path is not null union select original from artifact where original is not null${hasSources ? ' union select path from source_file' : ''}${hasCopies ? ' union select path from given_copy' : ''}`)
    return await run({ ...now, paths: rows.map((r) => Path.parse(r).path) })
  } finally { client.release(true); await pool.end() }
}
