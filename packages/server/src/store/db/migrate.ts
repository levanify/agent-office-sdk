import { Pool, type PoolClient } from 'pg'
import { readdir, readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { z } from 'zod'
import { createHash } from 'node:crypto'
import type { Addresses } from './connection.ts'

const folderOf = (): string => fileURLToPath(new URL('../../../migrations/', import.meta.url))
const accounts = ['office_app', 'office_door', 'office_work'] as const
const Done = z.object({ name: z.string(), print: z.string() })
const quoted = (text: string): string => `'${text.replaceAll("'", "''")}'`

export class OtherDatabase extends Error {
  readonly migration: string
  constructor(migration: string, why: string, cause?: unknown) { super(why, { cause }); this.migration = migration }
}
export function addressesOf(owner: string, password: string): Addresses {
  const of = (account: string): string => { const at = new URL(owner); at.username = account; at.password = password; return at.toString() }
  return { app: of('office_app'), door: of('office_door'), work: of('office_work') }
}
async function connected<T>(address: string, run: (client: PoolClient) => Promise<T>): Promise<T> {
  const pool = new Pool({ connectionString: address, max: 1 })
  const client = await pool.connect()
  try { return await run(client) } finally { client.release(); await pool.end() }
}
export async function makeAccounts(owner: string, password: string): Promise<void> {
  const general = new URL(owner)
  general.pathname = '/postgres'
  await connected(general.toString(), async (client) => {
    await client.query('begin')
    await client.query("select pg_advisory_xact_lock(hashtext('office accounts'))")
    const there = z.array(z.object({ rolname: z.string() })).parse((await client.query("select rolname from pg_roles where rolname like 'office\\_%'")).rows).map((r) => r.rolname)
    for (const group of ['office_gate', 'office_rows']) if (!there.includes(group)) await client.query(`create role ${group} nologin; grant ${group} to current_user`)
    for (const account of accounts) if (!there.includes(account)) await client.query(`create role ${account} login password ${quoted(password)}`)
    if (accounts.every((a) => !there.includes(a))) await client.query('grant office_rows to office_app, office_work')
    await client.query('commit')
  })
}
export const ownMigrations = async (): Promise<readonly string[]> => (await readdir(folderOf())).filter((f) => /^\d{3}-[a-z-]+\.sql$/.test(f)).sort()
export async function migrate(owner: string, password: string): Promise<readonly string[]> {
  await makeAccounts(owner, password)
  return connected(owner, async (client) => {
    await client.query("select pg_advisory_lock(hashtext('office migrations'))")
    await client.query('create table if not exists migration (name text primary key, print text not null, at timestamptz not null default now())')
    const done = new Map(z.array(Done).parse((await client.query('select name, print from migration')).rows).map((d) => [d.name, d.print]))
    const folder = folderOf(), own = await Promise.all((await ownMigrations()).map(async (name) => { const text = await readFile(`${folder}${name}`, 'utf8'); return { name, text, print: createHash('sha256').update(text).digest('hex') } }))
    const changed = own.find(({ name, print }) => done.has(name) && done.get(name) !== print), left = own.filter(({ name }) => !done.has(name))
    if (changed !== undefined) throw new OtherDatabase(changed.name, `The database was made with another version of ${changed.name} than the one in this program. Nothing in it was changed`)
    for (const { name, text, print } of left) {
      await client.query('begin')
      await client.query(text).catch((error: unknown) => { throw new OtherDatabase(name, `The database could not be brought up to date. ${name} does not fit to what is in it: ${error instanceof Error ? error.message : String(error)}`, error) })
      await client.query({ text: 'insert into migration (name, print) values ($1, $2)', values: [name, print] })
      await client.query('commit')
    }
    await client.query("select pg_advisory_unlock(hashtext('office migrations'))")
    return left.map(({ name }) => name)
  })
}
