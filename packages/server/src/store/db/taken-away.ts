import type { DatabaseTrouble } from './trouble.ts'
import { Effect, Schema } from 'effect'
import { ownData } from '@office/core'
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
  readHanded = ownData(Schema.Struct({ handed: Handed })),
  readKnown = ownData(Schema.Struct({ known: Last }))
const handed = Effect.fn('handed')(function* (
  client: Connected,
): Effect.fn.Return<typeof Handed.Type, DatabaseTrouble> {
  return readHanded((yield* client.query('select door.hand_outside() as handed')).rows[0]).handed
})
const keep = (client: Connected, { number, print }: Last): Effect.Effect<unknown, DatabaseTrouble> =>
  client.query({ text: 'select door.known_outside($1, $2)', values: [number, print] })
export const writeOutside = Effect.fn('writeOutside')(function* (
  client: Connected,
  list: OutsideList,
): Effect.fn.Return<void, DatabaseTrouble> {
  const { known, taken } = yield* handed(client)
  yield* keep(client, yield* list.add(taken, known))
})

const x =
  'jsonb_to_recordset($1::text::jsonb) x (number bigint, what text, organisation text, about text, whose text, role integer, at timestamptz)'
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
export const takeAwayAgain = Effect.fn('takeAwayAgain')(function* (
  client: Connected,
  entries: readonly Entry[],
): Effect.fn.Return<Again, DatabaseTrouble> {
  const values = [JSON.stringify(entries)]
  let access = 0
  for (const text of again) access += (yield* client.query({ text, values })).rowCount ?? 0
  for (const table of ['snapshot', 'review_item', 'draft_file', 'change'] as const)
    yield* client.query({ text: forget(table), values })
  const deleted =
    (yield* client.query({ text: `delete from artifact a where (a.organisation_id, a.id) in ${files}`, values }))
      .rowCount ?? 0
  yield* client.query('delete from taken_away')
  return { access, files: deleted }
})
export const knownIn = (owner: string): Effect.Effect<Last, DatabaseTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      return readKnown(
        (yield* client.query(
          "select jsonb_build_object('number', outside_number, 'print', outside_print) as known from installation",
        )).rows[0],
      ).known
    }),
  )
export const catchUp = (
  owner: string,
  place: OutsidePlace,
): Effect.Effect<{ readonly again: Again; readonly doubts: readonly Doubt[] }, DatabaseTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      const { known, taken } = yield* handed(client),
        list = outsideListIn(place),
        { entries, last, doubts } = yield* list.since(known)
      const done = entries.length === 0 ? { access: 0, files: 0 } : yield* takeAwayAgain(client, entries)
      yield* keep(client, yield* list.add(taken, last !== undefined && last.number > known.number ? last : known))
      return { again: done, doubts: known.number === 0 ? [] : doubts }
    }),
  )
