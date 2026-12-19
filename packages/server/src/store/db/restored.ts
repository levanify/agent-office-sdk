import { Pool, type PoolClient } from 'pg'
import { z } from 'zod'
import type { Since } from './outside-list.ts'
import { count } from './table.ts'
import { takeAwayAgain } from './taken-away.ts'

const Count = z.object({ count }), Text = z.object({ text: z.string() }), Access = z.object({ access: z.unknown() })
const counted = (rows: readonly unknown[]): number => Count.parse(rows[0]).count
async function within<T>(address: string, run: (client: PoolClient) => Promise<T>): Promise<T> {
  const pool = new Pool({ connectionString: address, max: 1 }), client = await pool.connect()
  try { return await run(client) } finally { client.release(true); await pool.end() }
}
const beside = (owner: string, name: string): string => { const at = new URL(owner); at.pathname = `/${name}`; return at.toString() }
const nameIn = (owner: string): string => new URL(owner).pathname.slice(1)

export interface Standby { readonly owner: string; readonly name: string }
export async function emptyDatabaseBeside(owner: string, stamp: string): Promise<Standby> {
  const name = `${nameIn(owner)}_restored_${stamp}`
  await within(beside(owner, 'postgres'), (client) => client.query(`create database "${name}"`))
  return { owner: beside(owner, name), name }
}
export const dropStandby = (owner: string, { name }: Standby): Promise<unknown> => within(beside(owner, 'postgres'), (client) => client.query(`drop database if exists "${name}" with (force)`))
export const stateOf = (owner: string): Promise<'not there' | 'empty' | 'in use' | 'free'> => {
  const name = nameIn(owner)
  return within(beside(owner, 'postgres'), async (client) => {
    if (counted((await client.query({ text: 'select count(*) from pg_database where datname = $1', values: [name] })).rows) === 0) return 'not there'
    if (counted((await client.query({ text: "select count(*) from pg_stat_activity where datname = $1 and usename like 'office\\_%'", values: [name] })).rows) > 0) return 'in use'
    return within(owner, async (its) => (counted((await its.query("select count(*) from pg_tables where schemaname = 'public' and tablename = 'installation'")).rows) === 0 ? 'empty' : 'free'))
  })
}
export const putInPlace = (owner: string, standby: Standby, stamp: string): Promise<string | undefined> => within(beside(owner, 'postgres'), async (client) => {
  const name = nameIn(owner), before = `${name}_before_${stamp}`
  await client.query('begin')
  const isThere = counted((await client.query({ text: 'select count(*) from pg_database where datname = $1', values: [name] })).rows) > 0
  if (isThere) await client.query(`alter database "${name}" rename to "${before}"`)
  await client.query(`alter database "${standby.name}" rename to "${name}"`)
  await client.query('commit')
  return isThere ? before : undefined
})
export const dropBefore = (owner: string): Promise<readonly string[]> => within(beside(owner, 'postgres'), async (client) => {
  const { rows } = await client.query({ text: "select datname as text from pg_database where starts_with(datname, $1) and right(datname, 14) ~ '^[0-9]{14}$' and length(datname) = length($1) + 14", values: [`${nameIn(owner)}_before_`] }), names = rows.map((r) => Text.parse(r).text)
  for (const name of names) await client.query(`drop database "${name}" with (force)`)
  return names
})
export const migrationsIn = (owner: string): Promise<readonly string[]> => within(owner, async (client) => (await client.query('select name as text from migration order by name')).rows.map((r) => Text.parse(r).text))
export const generationIn = (owner: string): Promise<string> => within(owner, async (client) => Text.parse((await client.query('select generation as text from installation')).rows[0]).text)

export const accessIn = (owner: string): Promise<unknown> => within(owner, async (client) => Access.parse((await client.query(`select jsonb_build_object(
  'members', (select coalesce(jsonb_agg(jsonb_build_object('o', organisation_id, 'p', person_id, 'admin', administrator, 'gone', left_at)), '[]') from member),
  'grants', (select coalesce(jsonb_agg(jsonb_build_object('o', organisation_id, 'at', coalesce(workspace_id, artifact_id), 'whom', coalesce(person_id, team_id, 'everyone'), 'role', role)), '[]') from "grant"),
  'places', (select coalesce(jsonb_agg(x), '[]') from (select organisation_id as o, id, restricted from artifact union all select organisation_id, id, false from workspace) x),
  'teams', (select coalesce(jsonb_agg(jsonb_build_object('o', organisation_id, 'id', id)), '[]') from team),
  'team_members', (select coalesce(jsonb_agg(jsonb_build_object('o', organisation_id, 't', team_id, 'p', person_id)), '[]') from team_member),
  'ended_keys', (select coalesce(jsonb_agg(jsonb_build_object('id', id, 'at', ended_at)), '[]') from signing_key where ended_at is not null),
  'passwords', (select coalesce(jsonb_agg(jsonb_build_object('subject', subject, 'salt', salt, 'hash', hash)), '[]') from password)) as access`)).rows[0]).access)

const takenAgain = [
  `update member m set administrator = x.admin from jsonb_to_recordset($1::jsonb -> 'members') x (o text, p text, admin boolean, gone timestamptz) where m.organisation_id = x.o and m.person_id = x.p and m.left_at is null and x.gone is null and m.administrator <> x.admin`,
  `update member m set left_at = x.gone, administrator = false from jsonb_to_recordset($1::jsonb -> 'members') x (o text, p text, gone timestamptz) where m.organisation_id = x.o and m.person_id = x.p and m.left_at is null and x.gone is not null`,
  `delete from team_member t using member m where m.organisation_id = t.organisation_id and m.person_id = t.person_id and m.left_at is not null and $1::jsonb is not null`,
  `delete from "grant" g using member m where m.organisation_id = g.organisation_id and m.person_id = g.person_id and m.left_at is not null and $1::jsonb is not null`,
  `delete from team_member t using jsonb_to_recordset($1::jsonb -> 'teams') x (o text, id text) where t.organisation_id = x.o and t.team_id = x.id and not exists (select from jsonb_to_recordset($1::jsonb -> 'team_members') y (o text, t text, p text) where y.o = t.organisation_id and y.t = t.team_id and y.p = t.person_id)`,
  `delete from "grant" g using jsonb_to_recordset($1::jsonb -> 'places') x (o text, id text) where g.organisation_id = x.o and coalesce(g.workspace_id, g.artifact_id) = x.id and not exists (select from jsonb_to_recordset($1::jsonb -> 'grants') y (o text, at text, whom text) where y.o = g.organisation_id and y.at = x.id and y.whom = coalesce(g.person_id, g.team_id, 'everyone'))`,
  `update "grant" g set role = y.role from jsonb_to_recordset($1::jsonb -> 'grants') y (o text, at text, whom text, role integer) where y.o = g.organisation_id and y.at = coalesce(g.workspace_id, g.artifact_id) and y.whom = coalesce(g.person_id, g.team_id, 'everyone') and y.role < g.role`,
  `update artifact a set restricted = true from jsonb_to_recordset($1::jsonb -> 'places') x (o text, id text, restricted boolean) where a.organisation_id = x.o and a.id = x.id and x.restricted and not a.restricted`,
  `update signing_key k set ended_at = x.at from jsonb_to_recordset($1::jsonb -> 'ended_keys') x (id text, at timestamptz) where k.id = x.id and k.ended_at is null`,
  `update password p set salt = x.salt, hash = x.hash from jsonb_to_recordset($1::jsonb -> 'passwords') x (subject text, salt text, hash text) where p.subject = x.subject and p.hash <> x.hash`,
] as const
const handedOut = [
  'update session set ended_at = now() where ended_at is null', "update approval set state = 'expired' where state = 'waiting'", 'update upload set ends_at = now() where ends_at > now()', 'update export set ends_at = now() where ends_at > now()',
  'update arrival set ends_at = now() where ends_at > now()', 'update code set ends_at = now() where ends_at > now()', 'update invite set ends_at = now() where used_at is null and ends_at > now()', 'delete from first_use where used_at is null', 'delete from single_use', 'delete from sent',
  'update job set done_at = now(), dropped = true where done_at is null and session_id is not null', 'update job set taken_until = null, claim = null where done_at is null and not exists (select from job o where o.organisation_id = job.organisation_id and o.what = job.what and o.about = job.about and o.id <> job.id and o.done_at is null)', 'update artifact set server_until = null where server_until is not null',
] as const
export interface Closed { readonly sessions: number; readonly takenAgain: number; readonly filesDeletedAgain: number; readonly withoutAdministrator: readonly string[] }
export const closeRestored = (owner: string, generation: string, accessSince: unknown, { entries, last }: Pick<Since, 'entries' | 'last'>): Promise<Closed> => within(owner, async (client) => {
  await client.query('begin')
  await client.query({ text: 'update installation set generation = $1', values: [generation] })
  let sessions = 0
  for (const [i, text] of handedOut.entries()) { const { rowCount } = await client.query(text); if (i === 0) sessions = rowCount ?? 0 }
  const { access, files } = await takeAwayAgain(client, entries)
  let again = access
  if (last !== undefined) await client.query({ text: 'update installation set outside_number = $1, outside_print = $2 where outside_number <= $1', values: [last.number, last.print] })
  await client.query('alter table member disable trigger keep_administrator')
  if (accessSince !== undefined) for (const text of takenAgain) again += (await client.query({ text, values: [JSON.stringify(accessSince)] })).rowCount ?? 0
  await client.query('alter table member enable trigger keep_administrator')
  const nobody = (await client.query('select name as text from organisation o where not door.has_administrator(o.id) order by name')).rows.map((r) => Text.parse(r).text)
  await client.query('commit')
  return { sessions, takenAgain: again, filesDeletedAgain: files, withoutAdministrator: nobody }
})
