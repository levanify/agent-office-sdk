import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { company, joins, makePlace, openOffice, type Company, type Place } from '../server/test-office.ts'
import type { Office } from '@office/server'
import { fillEveryKind } from './both-filled.ts'

const asSomebody = `create function tried(account text, place text, statement text) returns setof jsonb language plpgsql as $$ begin perform door.open(place, m.person_id, '', '', m.principals) from member m where m.organisation_id = place and m.administrator; execute format('set local role %I', account); return query execute 'select to_jsonb(q) from (' || statement || ') q'; end $$`
const wroteSomething = `create function wrote(account text, place text, statement text) returns text language plpgsql as $$ declare n integer; begin perform door.open(place, m.person_id, '', '', m.principals) from member m where m.organisation_id = place and m.administrator; execute format('set local role %I', account); execute statement; get diagnostics n = row_count; return n::text; exception when others then return sqlstate; end $$`
const refusedBy: ReadonlySet<string> = new Set(['0', '42501', '23503', '23505', '23514', '428C9'])
const ofEverybody: readonly string[] = [
  'installation',
  'person',
  'identity',
  'password',
  'client',
  'arrival',
  'code',
  'migration',
  'first_use',
  'single_use',
  'signed_once',
  'licence_time',
  'organisation',
]

describe('the rows of two organisations in one database', () => {
  let place: Place, office: Office, acme: Company, rival: Company
  const tables: { readonly name: string; readonly owned: boolean; readonly columns: readonly string[] }[] = []
  beforeAll(async () => {
    place = await makePlace()
    office = openOffice(place)
    acme = await company(office, 'acme')
    rival = await company(office, 'rival')
    await Promise.all([acme, rival].map(async (its) => fillEveryKind(its, await joins(office, its, 'ben', 'editor'))))
    await office.care.run()
    await place.database.ask(asSomebody)
    await place.database.ask(wroteSomething)
    for (const row of await place.database.ask(
      "select c.relname as name, array_agg(a.attname::text order by a.attnum) as columns from pg_class c join pg_namespace n on n.oid = c.relnamespace join pg_attribute a on a.attrelid = c.oid and a.attnum > 0 and not a.attisdropped where n.nspname = 'public' and c.relkind = 'r' group by 1",
    )) {
      const columns = Array.isArray(row['columns']) ? row['columns'].map(String) : []
      tables.push({ name: String(row['name']), owned: columns.includes('organisation_id'), columns })
    }
  }, 120_000)
  afterAll(async () => {
    await office.close()
    await place.drop()
  })
  const may = async (table: string, what: string): Promise<boolean> =>
    (
      await place.database.ask('select has_any_column_privilege($1, $2, $3) as may', ['office_app', `"${table}"`, what])
    )[0]?.['may'] === true

  it('O01 gives only the rows of one organisation to a query that forgets to say which', async () => {
    const mixed: string[] = [],
      filled: string[] = []
    for (const { name } of tables.filter((t) => t.owned)) {
      const both = await place.database.ask(`select count(distinct organisation_id)::int as n from "${name}"`)
      if (both[0]?.['n'] === 2) filled.push(name)
      if (!(await may(name, 'select'))) continue
      const seen = await place.database.ask(
        `select distinct t->>'id' as id from tried('office_app', $1, 'select organisation_id as id from "${name}"') t`,
        [acme.id],
      )
      if (seen.some((r) => r['id'] !== acme.id)) mixed.push(name)
    }
    expect(mixed).toEqual([])
    expect(filled.length, filled.join(' ')).toBeGreaterThan(20)
  }, 60_000)
  it('O01 changes, moves, deletes and adds no row of another organisation, whatever the statement says', async () => {
    const through: string[] = []
    const tries = async (name: string, statement: string): Promise<void> => {
      const [said] = await place.database.ask("select wrote('office_app', $1, $2) as said", [acme.id, statement])
      if (!refusedBy.has(String(said?.['said']))) through.push(`${name}: ${String(said?.['said'])} ${statement}`)
    }
    for (const { name, columns } of tables.filter((t) => t.owned)) {
      await tries(name, `update "${name}" set organisation_id = '${rival.id}'`)
      await tries(name, `delete from "${name}" where organisation_id = '${rival.id}'`)
      await tries(name, `insert into "${name}" select * from "${name}" where organisation_id = '${rival.id}'`)
      for (const column of columns)
        await tries(name, `update "${name}" set "${column}" = "${column}" where organisation_id = '${rival.id}'`)
    }
    expect(through).toEqual([])
  }, 60_000)
  it('O01 cannot hold a row that points into another organisation', async () => {
    const pointers = await place.database.ask(
      "select c.conname as name, c.conrelid::regclass::text as from_table, c.confrelid::regclass::text as to_table, (select bool_or(f.attname = 'organisation_id' and t.attname in ('organisation_id', 'id')) from unnest(c.conkey, c.confkey) as k(a, b) join pg_attribute f on f.attrelid = c.conrelid and f.attnum = k.a join pg_attribute t on t.attrelid = c.confrelid and t.attnum = k.b) as kept from pg_constraint c where c.contype = 'f'",
    )
    const owned = new Set(tables.filter((t) => t.owned).map((t) => t.name)),
      loose = pointers.filter(
        (p) => owned.has(String(p['from_table'])) && owned.has(String(p['to_table'])) && p['kept'] !== true,
      )
    expect(loose).toEqual([])
    expect(pointers.length).toBeGreaterThan(25)
  })
  it('O01 notices a new table that nobody protected', async () => {
    const unguarded = async (): Promise<readonly string[]> =>
      (
        await place.database.ask(
          "select c.relname as name from pg_class c join pg_namespace n on n.oid = c.relnamespace where n.nspname = 'public' and c.relkind in ('r', 'v', 'm', 'p') and (has_table_privilege('office_app', c.oid, 'select, insert, update, delete') or has_table_privilege('office_work', c.oid, 'select, insert, update, delete') or not c.relrowsecurity) and (not c.relrowsecurity or not exists (select from pg_policy p where p.polrelid = c.oid and p.polpermissive and pg_get_expr(p.polqual, p.polrelid) like '%organisation_id = %here()%')) order by 1",
        )
      )
        .map((r) => String(r['name']))
        .filter((name) => !ofEverybody.includes(name))
    expect(await unguarded()).toEqual([])
    await place.database.ask('create table forgotten (organisation_id text not null, says text)')
    await place.database.ask('create view everything as select organisation_id, title from artifact')
    expect(await unguarded()).toEqual(['everything', 'forgotten'])
    await place.database.ask('drop view everything')
    await place.database.ask('drop table forgotten')
  })
})
