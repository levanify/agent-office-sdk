import { z } from 'zod'
import { onceConnected } from './connected.ts'
import type { OutsideList } from './outside-list.ts'
import { writeOutside } from './taken-away.ts'
import { freshId, freshKey, printOf } from './fresh.ts'
import { CannotMove, plainColumns, rowText } from './moving-out.ts'
import { travels, type Travels } from './travelling.data.ts'

export interface Arriving { readonly archive: string; readonly organisation: { readonly id: string; readonly name: string; readonly made_at: string }; readonly openingPrint: string; readonly receipt: string }
export interface Coming { readonly person: string; readonly email: string; readonly administrator: boolean }
export interface Batch { readonly table: Travels | 'person'; readonly rows: readonly string[] }
const Number_ = z.object({ n: z.number() }), Here = z.object({ closed_for: z.string().nullable(), archive: z.string().nullable(), receipt: z.string().nullable() }), Named = z.object({ name: z.string() })

export const isHere = (owner: string, { archive, organisation: { id, name } }: Pick<Arriving, 'archive' | 'organisation'>): Promise<string | undefined> => onceConnected(owner, async (client) => {
  const [row] = (await client.query({ text: 'select o.closed_for, m.archive, m.receipt from organisation o left join move_in m on m.organisation_id = o.id where o.id = $1', values: [id] })).rows
  if (row === undefined) return undefined
  const its = Here.parse(row)
  if (its.closed_for === 'arriving' && its.archive === archive && its.receipt !== null) return its.receipt
  throw new CannotMove('here_already', `${name} is on this server already, from something else than this archive. Nothing was changed`)
})
export const loadRows = (owner: string, arriving: Arriving, coming: readonly Coming[], batches: AsyncIterable<Batch>): Promise<void> => onceConnected(owner, async (client) => {
  const { id, name, made_at: madeAt } = arriving.organisation, counted = async (text: string, values: readonly unknown[] = []): Promise<number> => Number_.parse((await client.query({ text, values: [...values] })).rows[0]).n
  await client.query("set local timezone = 'UTC'")
  await client.query('create temp table incoming (place bigint generated always as identity, name text not null, row jsonb not null) on commit drop')
  for await (const { table, rows } of batches) await client.query({ text: 'insert into incoming (name, row) select $1, x::jsonb from unnest($2::text[]) x', values: [table, rows] })
  await client.query('create index on incoming (name)')
  if (await counted("select count(*)::int as n from incoming where name <> 'person' and row ->> 'organisation_id' is distinct from $1", [id]) > 0) throw new CannotMove('damaged', 'This archive holds rows of another organisation. Nothing was changed')
  const ids = coming.map((c) => c.person), administrators = coming.filter((c) => c.administrator).map((c) => c.person)
  await client.query({ text: "update incoming set row = row || jsonb_build_object('left_at', coalesce(nullif(row -> 'left_at', 'null'), to_jsonb(now())), 'administrator', false) where name = 'member' and not row ->> 'person_id' = any ($1)", values: [ids] })
  await client.query({ text: "update incoming set row = row || jsonb_build_object('left_at', null, 'administrator', row ->> 'person_id' = any ($2)) where name = 'member' and row ->> 'person_id' = any ($1)", values: [ids, administrators] })
  await client.query({ text: "delete from incoming where name in ('grant', 'team_member') and row ->> 'person_id' is not null and not row ->> 'person_id' = any ($1)", values: [ids] })
  if (await counted("select count(*)::int as n from incoming i join person p on p.id = i.row ->> 'id' join member m on m.person_id = p.id where i.name = 'person' and not exists (select from identity d where d.person_id = p.id)") > 0) throw new CannotMove('waits_elsewhere', 'Somebody in this archive is waiting on this server for another organisation already. Let them sign in there first. Nothing was changed')
  await client.query({ text: 'insert into organisation (id, name, made_at) values ($1, $2, $3)', values: [id, name, madeAt] })
  await client.query("insert into person (id, name, email, colour) select p.id, p.name, p.email, p.colour from incoming i cross join lateral jsonb_populate_record(null::person, i.row) p where i.name = 'person' on conflict (id) do nothing")
  const inOrder = (await client.query('select name from door.in_order() order by place')).rows.map((r) => Named.parse(r).name)
  for (const table of inOrder.flatMap((one) => travels.filter((t) => t === one))) {
    const columns = (await plainColumns(client, table)).map((c) => `"${c}"`), text = await rowText(client, table)
    await client.query({ text: `insert into "${table}" (${columns.join(', ')}) select ${columns.map((c) => `r.${c}`).join(', ')} from incoming i cross join lateral jsonb_populate_record(null::public."${table}", i.row) r where i.name = $1 order by i.place`, values: [table] })
    const missing = await counted(`select count(*)::int as n from ((select row from incoming where name = $1) except all (select ${text} from "${table}" t where t.organisation_id = $2)) x`, [table, id])
    const more = await counted(`select ((select count(*) from "${table}" where organisation_id = $2) - (select count(*) from incoming where name = $1))::int as n`, [table, id])
    if (missing !== 0 || more !== 0) throw new CannotMove('damaged', `After reading, ${table} is not the same as in the archive (${missing} rows differ, ${more} too many). Nothing was changed`)
  }
  await client.query({ text: 'insert into move_in (organisation_id, archive, opening_print, receipt) values ($1, $2, $3, $4)', values: [id, arriving.archive, arriving.openingPrint, arriving.receipt] })
  await client.query({ text: "update organisation set closed_at = now(), closed_for = 'arriving' where id = $1", values: [id] })
})

export interface Link { readonly person: string; readonly name: string; readonly email: string; readonly key: string }
export const linksFor = (owner: string, organisation: string, emails: ReadonlyMap<string, string>): Promise<readonly Link[]> => onceConnected(owner, async (client) => {
  const Person = z.object({ id: z.string(), name: z.string(), email: z.string(), administrator: z.boolean() })
  const people = (await client.query({ text: 'select p.id, p.name, p.email, m.administrator from member m join person p on p.id = m.person_id where m.organisation_id = $1 and m.left_at is null and not exists (select from identity i where i.person_id = p.id) order by p.name, p.id', values: [organisation] })).rows.map((r) => Person.parse(r))
  const links: Link[] = []
  await client.query({ text: 'update invite set ends_at = now() where organisation_id = $1 and becomes is not null and used_at is null', values: [organisation] })
  for (const { id, name, email: before, administrator } of people) {
    const key = freshKey('in'), email = (emails.get(id) ?? before).toLowerCase()
    await client.query({ text: "insert into invite (organisation_id, id, key_print, email, administrator, invited_by, becomes, ends_at) values ($1, $2, $3, $4, $5, $6, $6, now() + interval '30 days')", values: [organisation, freshId('n'), printOf(key), email, administrator, id] })
    links.push({ person: id, name, email, key })
  }
  return links
})
export const openArrived = (owner: string, organisation: string, opening: string, outside: OutsideList): Promise<void> => onceConnected(owner, async (client) => {
  const Print = z.object({ closed_for: z.string().nullable(), opening_print: z.string() }), [row] = (await client.query({ text: 'select o.closed_for, m.opening_print from organisation o join move_in m on m.organisation_id = o.id where o.id = $1 for update of o', values: [organisation] })).rows
  if (row === undefined) throw new CannotMove('not_here', `No archive of ${organisation} was read on this server`)
  const its = Print.parse(row)
  if (its.opening_print !== printOf(opening.trim())) throw new CannotMove('wrong_code', 'This is not the opening code. The old server shows it after it has closed. Nothing was changed')
  if (its.closed_for === null) return
  if (its.closed_for !== 'arriving') throw new CannotMove('closed', 'This organisation is closed for another reason. Nothing was changed')
  await client.query({ text: 'select door.reopen($1, now())', values: [organisation] })
  await client.query({ text: 'update move_in set opened_at = now() where organisation_id = $1', values: [organisation] })
  await writeOutside(client, outside)
})
export const forgetArrived = (owner: string, organisation: string): Promise<void> => onceConnected(owner, async (client) => {
  const { rowCount } = await client.query({ text: "update organisation set closed_for = 'deleting' where id = $1 and closed_for = 'arriving'", values: [organisation] })
  const { rows } = await client.query({ text: "select count(*)::int as n from organisation where id = $1 and closed_for is distinct from 'deleting'", values: [organisation] })
  if (Number_.parse(rows[0]).n > 0) throw new CannotMove('here_already', 'Only an organisation that has arrived and was never opened can be forgotten. Nothing was changed')
  if (rowCount === 1) { await client.query({ text: "select door.open($1, '', '')", values: [organisation] }); await client.query('select door.delete_organisation()') }
})
