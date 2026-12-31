import { readdir, readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { Schema } from 'effect'
import { createHash } from 'node:crypto'
import { withClient, type Connected } from './connected.ts'
import type { Addresses } from './connection.ts'

const folderOf = (): string => fileURLToPath(new URL('../../../migrations/', import.meta.url))
const groups = ['office_gate', 'office_rows'] as const
const accounts = ['office_app', 'office_door', 'office_work'] as const
const Done = Schema.Struct({ name: Schema.String, print: Schema.String })
const quoted = (text: string): string => `'${text.replaceAll("'", "''")}'`

export class OtherDatabase extends Error {
  readonly migration: string
  constructor(migration: string, why: string, cause?: unknown) {
    super(why, { cause })
    this.migration = migration
  }
}
export function addressesOf(owner: string, password: string, pooler = owner): Addresses {
  const of = (account: (typeof accounts)[number], through: string): string => {
    const at = new URL(through),
      [branch = ''] = /[.|].*$/.exec(decodeURIComponent(at.username)) ?? []
    at.username = account + branch
    at.password = password
    return at.toString()
  }
  return {
    app: of('office_app', pooler),
    door: of('office_door', pooler),
    work: of('office_work', pooler),
    news: of('office_work', owner),
  }
}
export async function makeAccounts(owner: string, password: string): Promise<void> {
  const general = new URL(owner)
  general.pathname = '/postgres'
  await withClient(general.toString(), async (client) => {
    await client.query('begin')
    await client.query("select pg_advisory_xact_lock(hashtext('office accounts'))")
    const isTrue = async (text: string, values: readonly string[]): Promise<boolean> =>
      Schema.decodeUnknownSync(Schema.Struct({ yes: Schema.Boolean }))((await client.query({ text, values })).rows[0])
        .yes
    const make = async (role: string, how: string): Promise<void> => {
      if (!(await isTrue('select to_regrole($1) is not null as yes', [role])))
        await client.query(`create role ${role} ${how}`)
    }
    const joins = async (role: string, group: string): Promise<void> => {
      if (!(await isTrue("select pg_has_role($1, $2, 'usage') and pg_has_role($1, $2, 'set') as yes", [role, group])))
        await client.query(`grant ${group} to "${role}"`)
    }
    const { me } = Schema.decodeUnknownSync(Schema.Struct({ me: Schema.String }))(
      (await client.query('select current_user::text as me')).rows[0],
    )
    for (const group of groups) await make(group, 'nologin')
    for (const account of accounts) await make(account, `login password ${quoted(password)}`)
    for (const group of groups) await joins(me, group)
    for (const account of ['office_app', 'office_work']) await joins(account, 'office_rows')
    await client.query('commit')
  })
}
const letGateMake = (client: Pick<Connected, 'query'>, how: string): Promise<unknown> =>
  client.query(`do $$ begin if to_regnamespace('door') is not null then ${how}; end if; end $$`)
export const ownMigrations = async (): Promise<readonly string[]> =>
  (await readdir(folderOf())).filter((f) => /^\d{3}-[a-z-]+\.sql$/.test(f)).sort()
export async function migrate(owner: string, password: string): Promise<readonly string[]> {
  await makeAccounts(owner, password)
  return withClient(owner, async (client) => {
    await client.query("select pg_advisory_lock(hashtext('office migrations'))")
    await client.query(
      'create table if not exists migration (name text primary key, print text not null, at timestamptz not null default now())',
    )
    const done = new Map(
      Schema.decodeUnknownSync(Schema.Array(Done))((await client.query('select name, print from migration')).rows).map(
        (d) => [d.name, d.print],
      ),
    )
    const folder = folderOf(),
      own = await Promise.all(
        (await ownMigrations()).map(async (name) => {
          const text = await readFile(`${folder}${name}`, 'utf8')
          return { name, text, print: createHash('sha256').update(text).digest('hex') }
        }),
      )
    const changed = own.find(({ name, print }) => done.has(name) && done.get(name) !== print),
      left = own.filter(({ name }) => !done.has(name))
    if (changed !== undefined)
      throw new OtherDatabase(
        changed.name,
        `The database was made with another version of ${changed.name} than the one in this program. Nothing in it was changed`,
      )
    for (const { name, text, print } of left) {
      await client.query('begin')
      await letGateMake(client, 'grant create on schema door to office_gate')
      await client.query(text).catch((error: unknown) => {
        throw new OtherDatabase(
          name,
          `The database could not be brought up to date. ${name} does not fit to what is in it: ${error instanceof Error ? error.message : String(error)}`,
          error,
        )
      })
      await letGateMake(client, 'revoke create on schema door from office_gate')
      await client.query({ text: 'insert into migration (name, print) values ($1, $2)', values: [name, print] })
      await client.query('commit')
    }
    await client.query("select pg_advisory_unlock(hashtext('office migrations'))")
    return left.map(({ name }) => name)
  })
}
