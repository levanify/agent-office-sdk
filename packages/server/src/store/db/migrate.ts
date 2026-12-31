import { onDisk, type DatabaseTrouble, type DiskRefused } from './trouble.ts'
import { readdir, readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { Effect, Schema } from 'effect'
import { ownData } from '@office/core'
import { createHash } from 'node:crypto'
import { withClient, type Connected } from './connected.ts'
import type { Addresses } from './connection.ts'

const folderOf = (): string => fileURLToPath(new URL('../../../migrations/', import.meta.url))
const groups = ['office_gate', 'office_rows'] as const
const accounts = ['office_app', 'office_door', 'office_work'] as const
const readYes = ownData(Schema.Struct({ yes: Schema.Boolean })),
  readMe = ownData(Schema.Struct({ me: Schema.String })),
  readDone = ownData(Schema.Array(Schema.Struct({ name: Schema.String, print: Schema.String })))
const quoted = (text: string): string => `'${text.replaceAll("'", "''")}'`

export class OtherDatabase extends Schema.TaggedError<OtherDatabase, { readonly brand: unique symbol }>()(
  'OtherDatabase',
  {
    message: Schema.String,
    migration: Schema.String,
    cause: Schema.optional(Schema.Defect()),
  },
) {}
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
export const makeAccounts = Effect.fn('makeAccounts')(function* (
  owner: string,
  password: string,
): Effect.fn.Return<void, DatabaseTrouble> {
  const general = new URL(owner)
  general.pathname = '/postgres'
  yield* withClient(general.toString(), (client) =>
    Effect.gen(function* () {
      yield* client.query('begin')
      yield* client.query("select pg_advisory_xact_lock(hashtext('office accounts'))")
      const isTrue = (text: string, values: readonly string[]): Effect.Effect<boolean, DatabaseTrouble> =>
        Effect.gen(function* () {
          return readYes((yield* client.query({ text, values })).rows[0]).yes
        })
      const make = (role: string, how: string): Effect.Effect<void, DatabaseTrouble> =>
        Effect.gen(function* () {
          if (!(yield* isTrue('select to_regrole($1) is not null as yes', [role])))
            yield* client.query(`create role ${role} ${how}`)
        })
      const joins = (role: string, group: string): Effect.Effect<void, DatabaseTrouble> =>
        Effect.gen(function* () {
          if (
            !(yield* isTrue("select pg_has_role($1, $2, 'usage') and pg_has_role($1, $2, 'set') as yes", [role, group]))
          )
            yield* client.query(`grant ${group} to "${role}"`)
        })
      const { me } = readMe((yield* client.query('select current_user::text as me')).rows[0])
      for (const group of groups) yield* make(group, 'nologin')
      for (const account of accounts) yield* make(account, `login password ${quoted(password)}`)
      for (const group of groups) yield* joins(me, group)
      for (const account of ['office_app', 'office_work']) yield* joins(account, 'office_rows')
      yield* client.query('commit')
    }),
  )
})
const letGateMake = (client: Pick<Connected, 'query'>, how: string): Effect.Effect<unknown, DatabaseTrouble> =>
  client.query(`do $$ begin if to_regnamespace('door') is not null then ${how}; end if; end $$`)
export const ownMigrations = Effect.fn('ownMigrations')(function* (): Effect.fn.Return<readonly string[], DiskRefused> {
  return (yield* onDisk(() => readdir(folderOf()))).filter((f) => /^\d{3}-[a-z-]+\.sql$/.test(f)).sort()
})
export const migrate = Effect.fn('migrate')(function* (
  owner: string,
  password: string,
): Effect.fn.Return<readonly string[], DatabaseTrouble | OtherDatabase> {
  yield* makeAccounts(owner, password)
  return yield* withClient(owner, (client) =>
    Effect.gen(function* () {
      yield* client.query("select pg_advisory_lock(hashtext('office migrations'))")
      yield* client.query(
        'create table if not exists migration (name text primary key, print text not null, at timestamptz not null default now())',
      )
      const done = new Map(
        readDone((yield* client.query('select name, print from migration')).rows).map((d) => [d.name, d.print]),
      )
      const folder = folderOf(),
        own = yield* Effect.all(
          (yield* ownMigrations()).map((name) =>
            Effect.gen(function* () {
              const text = yield* onDisk(() => readFile(`${folder}${name}`, 'utf8'))
              return { name, text, print: createHash('sha256').update(text).digest('hex') }
            }),
          ),
          { concurrency: 'unbounded' },
        )
      const changed = own.find(({ name, print }) => done.has(name) && done.get(name) !== print),
        left = own.filter(({ name }) => !done.has(name))
      if (changed !== undefined)
        return yield* new OtherDatabase({
          migration: changed.name,
          message: `The database was made with another version of ${changed.name} than the one in this program. Nothing in it was changed`,
        })
      for (const { name, text, print } of left) {
        yield* client.query('begin')
        yield* letGateMake(client, 'grant create on schema door to office_gate')
        yield* client.query(text).pipe(
          Effect.mapError(
            (cause) =>
              new OtherDatabase({
                migration: name,
                message: `The database could not be brought up to date. ${name} does not fit to what is in it: ${cause.message}`,
                cause,
              }),
          ),
        )
        yield* letGateMake(client, 'revoke create on schema door from office_gate')
        yield* client.query({ text: 'insert into migration (name, print) values ($1, $2)', values: [name, print] })
        yield* client.query('commit')
      }
      yield* client.query("select pg_advisory_unlock(hashtext('office migrations'))")
      return left.map(({ name }) => name)
    }),
  )
})
