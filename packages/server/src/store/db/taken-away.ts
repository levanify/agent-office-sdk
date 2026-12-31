import { Schema } from 'effect'
import { onceConnected, type Connected } from './connected.ts'
import {
  Last,
  outsideListIn,
  Taken,
  type Doubt,
  type Entry,
  type OutsideList,
  type OutsidePlace,
} from './outside-list.ts'

const Handed = Schema.Struct({ known: Last, taken: Schema.Array(Taken) }),
  Known = Schema.Struct({ known: Last })
const handed = async (client: Connected): Promise<typeof Handed.Type> =>
  Schema.decodeUnknownSync(Schema.Struct({ handed: Handed }))(
    (await client.query('select door.hand_outside() as handed')).rows[0],
  ).handed
const keep = (client: Connected, { number, print }: Last): Promise<unknown> =>
  client.query({ text: 'select door.known_outside($1, $2)', values: [number, print] })
export async function writeOutside(client: Connected, list: OutsideList): Promise<void> {
  const { known, taken } = await handed(client)
  await keep(client, await list.add(taken, known))
}

const x =
  'jsonb_to_recordset($1::jsonb) x (number bigint, what text, organisation text, about text, whose text, role integer, at timestamptz)'
const files = `(select x.organisation, x.about from ${x} where x.what = 'file')`
const again = [
  `delete from "grant" g using ${x} where x.what = 'grant' and g.organisation_id = x.organisation and coalesce(g.workspace_id, g.artifact_id) = x.about and g.principal = x.whose`,
  `update "grant" g set role = x.role from (select x.organisation, x.about, x.whose, min(x.role) as role from ${x} where x.what = 'role' group by 1, 2, 3) x where g.organisation_id = x.organisation and coalesce(g.workspace_id, g.artifact_id) = x.about and g.principal = x.whose and g.role > x.role`,
  `update artifact a set restricted = true from ${x} where x.what = 'restricted' and a.organisation_id = x.organisation and a.id = x.about and not a.restricted`,
  `update artifact a set workspace_id = coalesce((select w.id from workspace w where w.organisation_id = x.organisation and w.id = x.whose), a.workspace_id), folder_id = null, moved_in = 0, restricted = a.restricted or not exists (select from workspace w where w.organisation_id = x.organisation and w.id = x.whose)
    from (select distinct on (x.organisation, x.about) x.* from ${x} where x.what = 'file_moved' order by x.organisation, x.about, x.number desc) x where a.organisation_id = x.organisation and a.id = x.about and a.workspace_id <> x.whose`,
] as const
const forget = (table: 'snapshot' | 'review_item' | 'draft_file' | 'change'): string =>
  `delete from ${table} t where (t.organisation_id, t.artifact_id) in ${files}`

export interface Again {
  readonly access: number
  readonly files: number
}
export async function takeAwayAgain(client: Connected, entries: readonly Entry[]): Promise<Again> {
  const values = [entries]
  let access = 0
  for (const text of again) access += (await client.query({ text, values })).rowCount ?? 0
  for (const table of ['snapshot', 'review_item', 'draft_file', 'change'] as const)
    await client.query({ text: forget(table), values })
  const deleted =
    (await client.query({ text: `delete from artifact a where (a.organisation_id, a.id) in ${files}`, values }))
      .rowCount ?? 0
  await client.query('delete from taken_away')
  return { access, files: deleted }
}
export const knownIn = (owner: string): Promise<Last> =>
  onceConnected(
    owner,
    async (client) =>
      Schema.decodeUnknownSync(Known)(
        (
          await client.query(
            "select jsonb_build_object('number', outside_number, 'print', outside_print) as known from installation",
          )
        ).rows[0],
      ).known,
  )
export const catchUp = (
  owner: string,
  place: OutsidePlace,
): Promise<{ readonly again: Again; readonly doubts: readonly Doubt[] }> =>
  onceConnected(owner, async (client) => {
    const { known, taken } = await handed(client),
      list = outsideListIn(place),
      { entries, last, doubts } = await list.since(known)
    const done = entries.length === 0 ? { access: 0, files: 0 } : await takeAwayAgain(client, entries)
    await keep(client, await list.add(taken, last !== undefined && last.number > known.number ? last : known))
    return { again: done, doubts: known.number === 0 ? [] : doubts }
  })
