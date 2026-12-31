import type { DatabaseTrouble } from './trouble.ts'
import { Effect, Schema } from 'effect'
import { withClient } from './connected.ts'
import type { Since } from './outside-list.ts'
import { count } from './table.ts'
import { takeAwayAgain } from './taken-away.ts'

const Count = Schema.Struct({ count }),
  Text = Schema.Struct({ text: Schema.String }),
  Access = Schema.Struct({ access: Schema.Unknown })
const counted = (rows: readonly unknown[]): number => Schema.decodeUnknownSync(Count)(rows[0]).count
const beside = (owner: string, name: string): string => {
  const at = new URL(owner)
  at.pathname = `/${name}`
  return at.toString()
}
const nameIn = (owner: string): string => new URL(owner).pathname.slice(1)

export interface Standby {
  readonly owner: string
  readonly name: string
}
export const emptyDatabaseBeside = Effect.fn('emptyDatabaseBeside')(function* (
  owner: string,
  stamp: string,
): Effect.fn.Return<Standby, DatabaseTrouble> {
  const name = `${nameIn(owner)}_restored_${stamp}`
  yield* withClient(beside(owner, 'postgres'), (client) => client.query(`create database "${name}"`))
  return { owner: beside(owner, name), name }
})
export const dropStandby = (owner: string, { name }: Standby): Effect.Effect<unknown, DatabaseTrouble> =>
  withClient(beside(owner, 'postgres'), (client) => client.query(`drop database if exists "${name}" with (force)`))
export const stateOf = (owner: string): Effect.Effect<'not there' | 'empty' | 'in use' | 'free', DatabaseTrouble> => {
  const name = nameIn(owner)
  return withClient(beside(owner, 'postgres'), (client) =>
    Effect.gen(function* () {
      if (
        counted(
          (yield* client.query({ text: 'select count(*) from pg_database where datname = $1', values: [name] })).rows,
        ) === 0
      )
        return 'not there'
      if (
        counted(
          (yield* client.query({
            text: "select count(*) from pg_stat_activity where datname = $1 and usename like 'office\\_%'",
            values: [name],
          })).rows,
        ) > 0
      )
        return 'in use'
      return yield* withClient(owner, (its) =>
        Effect.gen(function* () {
          return counted(
            (yield* its.query(
              "select count(*) from pg_tables where schemaname = 'public' and tablename = 'installation'",
            )).rows,
          ) === 0
            ? 'empty'
            : 'free'
        }),
      )
    }),
  )
}
export const putInPlace = (
  owner: string,
  standby: Standby,
  stamp: string,
): Effect.Effect<string | undefined, DatabaseTrouble> =>
  withClient(beside(owner, 'postgres'), (client) =>
    Effect.gen(function* () {
      const name = nameIn(owner),
        before = `${name}_before_${stamp}`
      yield* client.query('begin')
      const isThere =
        counted(
          (yield* client.query({ text: 'select count(*) from pg_database where datname = $1', values: [name] })).rows,
        ) > 0
      if (isThere) yield* client.query(`alter database "${name}" rename to "${before}"`)
      yield* client.query(`alter database "${standby.name}" rename to "${name}"`)
      yield* client.query('commit')
      return isThere ? before : undefined
    }),
  )
export const dropBefore = (owner: string): Effect.Effect<readonly string[], DatabaseTrouble> =>
  withClient(beside(owner, 'postgres'), (client) =>
    Effect.gen(function* () {
      const { rows } = yield* client.query({
          text: "select datname as text from pg_database where starts_with(datname, $1) and right(datname, 14) ~ '^[0-9]{14}$' and length(datname) = length($1) + 14",
          values: [`${nameIn(owner)}_before_`],
        }),
        names = rows.map((r) => Schema.decodeUnknownSync(Text)(r).text)
      for (const name of names) yield* client.query(`drop database "${name}" with (force)`)
      return names
    }),
  )
export const migrationsIn = (owner: string): Effect.Effect<readonly string[], DatabaseTrouble> =>
  withClient(owner, (client) =>
    Effect.gen(function* () {
      return (yield* client.query('select name as text from migration order by name')).rows.map(
        (r) => Schema.decodeUnknownSync(Text)(r).text,
      )
    }),
  )
export const generationIn = (owner: string): Effect.Effect<string, DatabaseTrouble> =>
  withClient(owner, (client) =>
    Effect.gen(function* () {
      return Schema.decodeUnknownSync(Text)(
        (yield* client.query('select generation as text from installation')).rows[0],
      ).text
    }),
  )

export const accessIn = (owner: string): Effect.Effect<unknown, DatabaseTrouble> =>
  withClient(owner, (client) =>
    Effect.gen(function* () {
      return Schema.decodeUnknownSync(Access)(
        (yield* client.query(`select jsonb_build_object(
  'grants', (select coalesce(jsonb_agg(jsonb_build_object('o', organisation_id, 'at', coalesce(workspace_id, artifact_id), 'whom', principal, 'role', role)), '[]') from "grant"),
  'places', (select coalesce(jsonb_agg(x), '[]') from (select organisation_id as o, id, restricted from artifact union all select organisation_id, id, false from workspace) x)) as access`))
          .rows[0],
      ).access
    }),
  )

const takenAgain = [
  `delete from "grant" g using jsonb_to_recordset($1::jsonb -> 'places') x (o text, id text) where g.organisation_id = x.o and coalesce(g.workspace_id, g.artifact_id) = x.id and not exists (select from jsonb_to_recordset($1::jsonb -> 'grants') y (o text, at text, whom text) where y.o = g.organisation_id and y.at = x.id and y.whom = g.principal)`,
  `update "grant" g set role = y.role from jsonb_to_recordset($1::jsonb -> 'grants') y (o text, at text, whom text, role integer) where y.o = g.organisation_id and y.at = coalesce(g.workspace_id, g.artifact_id) and y.whom = g.principal and y.role < g.role`,
  `update artifact a set restricted = true from jsonb_to_recordset($1::jsonb -> 'places') x (o text, id text, restricted boolean) where a.organisation_id = x.o and a.id = x.id and x.restricted and not a.restricted`,
] as const
const handedOut = [
  "update approval set state = 'expired' where state = 'waiting'",
  'update upload set ends_at = now() where ends_at > now()',
  'update export set ends_at = now() where ends_at > now()',
  'delete from single_use',
  'delete from sent',
  'update job set taken_until = null, claim = null where done_at is null and not exists (select from job o where o.organisation_id = job.organisation_id and o.what = job.what and o.about = job.about and o.id <> job.id and o.done_at is null)',
  'update artifact set server_until = null where server_until is not null',
] as const
export interface Closed {
  readonly takenAgain: number
  readonly filesDeletedAgain: number
}
export const closeRestored = (
  owner: string,
  generation: string,
  accessSince: unknown,
  { entries, last }: Pick<Since, 'entries' | 'last'>,
): Effect.Effect<Closed, DatabaseTrouble> =>
  withClient(owner, (client) =>
    Effect.gen(function* () {
      yield* client.query('begin')
      yield* client.query({ text: 'update installation set generation = $1', values: [generation] })
      for (const text of handedOut) yield* client.query(text)
      const { access, files } = yield* takeAwayAgain(client, entries)
      let again = access
      if (last !== undefined)
        yield* client.query({
          text: 'update installation set outside_number = $1, outside_print = $2 where outside_number <= $1',
          values: [last.number, last.print],
        })
      if (accessSince !== undefined)
        for (const text of takenAgain) again += (yield* client.query({ text, values: [accessSince] })).rowCount ?? 0
      yield* client.query('commit')
      return { takenAgain: again, filesDeletedAgain: files }
    }),
  )
