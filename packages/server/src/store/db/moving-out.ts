import { Schema } from 'effect'
import { date } from '@office/core'
import { onceConnected, type Connected } from './connected.ts'
import type { OutsideList } from './outside-list.ts'
import { writeOutside } from './taken-away.ts'
import { changedOnTheWay, type Travels } from './travelling.data.ts'

type WhyNot =
  | 'how'
  | 'not_here'
  | 'here_already'
  | 'not_asked'
  | 'not_yet'
  | 'still_working'
  | 'closed'
  | 'has_moved'
  | 'not_moving'
  | 'no_archive'
  | 'wrong_receipt'
  | 'wrong_code'
  | 'damaged'
  | 'other_version'
export class CannotMove extends Error {
  readonly reason: WhyNot
  constructor(reason: WhyNot, says: string) {
    super(says)
    this.reason = reason
  }
}
const Standing = Schema.Struct({
  name: Schema.String,
  made_at: Schema.String,
  closed_for: Schema.NullOr(Schema.String),
  code: Schema.NullOr(Schema.String),
  goes_from: Schema.NullOr(date),
  waits: Schema.NullOr(Schema.Boolean),
  archive: Schema.NullOr(Schema.String),
  opening: Schema.NullOr(Schema.String),
  receipt: Schema.NullOr(Schema.String),
})
export type Standing = typeof Standing.Type
async function standing(client: Connected, organisation: string): Promise<Standing> {
  const { rows } = await client.query({
    text: 'select o.name, o.made_at::text, o.closed_for, m.code, m.goes_from, m.goes_from > now() as waits, m.archive, m.opening, m.receipt from organisation o left join move_out m on m.organisation_id = o.id where o.id = $1 for update of o',
    values: [organisation],
  })
  if (rows.length === 0) throw new CannotMove('not_here', `There is no organisation ${organisation} here`)
  return Schema.decodeUnknownSync(Standing)(rows[0])
}
const inWords = (at: Date): string => at.toISOString().slice(0, 16).replace('T', ' ')
export const beginCopying = (owner: string, organisation: string): Promise<{ readonly code: string }> =>
  onceConnected(owner, async (client) => {
    await client.query("set local lock_timeout = '60s'")
    await client
      .query({ text: "select pg_advisory_xact_lock(hashtextextended('open ' || $1, 0))", values: [organisation] })
      .catch((error: unknown) => {
        if (typeof error === 'object' && error !== null && 'code' in error && error.code === '55P03')
          throw new CannotMove('still_working', 'Somebody is still working. Nothing was changed. Try again in a minute')
        throw error
      })
    const its = await standing(client, organisation)
    if (its.code === null || its.goes_from === null)
      throw new CannotMove(
        'not_asked',
        `No administrator of ${its.name} has asked for a move. They do that on the page /organisation/move`,
      )
    if (its.waits === true)
      throw new CannotMove(
        'not_yet',
        `${its.name} can move from ${inWords(its.goes_from)} UTC on. Until then the owners of restricted files can decide what happens to them`,
      )
    if (its.closed_for !== null && its.closed_for !== 'copying')
      throw new CannotMove('closed', `${its.name} is closed here already. Nothing was changed`)
    await client.query({
      text: "update organisation set closed_at = coalesce(closed_at, now()), closed_for = 'copying' where id = $1",
      values: [organisation],
    })
    return { code: its.code }
  })
export const keepSecrets = (
  owner: string,
  organisation: string,
  { archive, opening, receipt }: { readonly archive: string; readonly opening: string; readonly receipt: string },
): Promise<unknown> =>
  onceConnected(owner, (client) =>
    client.query({
      text: 'update move_out set archive = $2, opening = $3, receipt = $4 where organisation_id = $1',
      values: [organisation, archive, opening, receipt],
    }),
  )
export const openAgain = (owner: string, organisation: string): Promise<void> =>
  onceConnected(owner, async (client) => {
    const its = await standing(client, organisation)
    if (its.closed_for === 'moved')
      throw new CannotMove(
        'has_moved',
        `${its.name} has moved, and its new server may be open. It cannot be opened here again`,
      )
    if (its.closed_for !== 'copying')
      throw new CannotMove('not_moving', `${its.name} is not being moved. Nothing was changed`)
    await client.query({
      text: 'update move_out set archive = null, opening = null, receipt = null where organisation_id = $1',
      values: [organisation],
    })
    await client.query({ text: 'select door.reopen($1, now())', values: [organisation] })
  })
export const closeForGood = (
  owner: string,
  organisation: string,
  receipt: string,
  outside: OutsideList,
): Promise<string> =>
  onceConnected(owner, async (client) => {
    const its = await standing(client, organisation)
    if (its.opening === null || its.receipt === null || (its.closed_for !== 'copying' && its.closed_for !== 'moved'))
      throw new CannotMove('no_archive', `There is no finished archive of ${its.name}. Make it first`)
    if (its.receipt !== receipt.trim())
      throw new CannotMove(
        'wrong_receipt',
        'This is not the receipt of the last archive. The new server shows it after it has read that archive completely. Nothing was changed',
      )
    for (const text of [
      'update upload set ends_at = now() where organisation_id = $1 and ends_at > now()',
      'update export set ends_at = now() where organisation_id = $1 and ends_at > now()',
      "update organisation set closed_at = case when closed_for = 'moved' then closed_at else now() end, closed_for = 'moved' where id = $1",
    ])
      await client.query({ text, values: [organisation] })
    await writeOutside(client, outside)
    return its.opening
  })

const Named = Schema.Struct({ name: Schema.String }),
  Row = Schema.Struct({ row: Schema.String, artifact: Schema.NullOr(Schema.String) })
const Artifact = Schema.Struct({ id: Schema.String, gone: Schema.Boolean }),
  Use = Schema.Struct({ source: Schema.String, artifact: Schema.String })
export type MovingRow = typeof Row.Type
export interface Source {
  readonly migrations: readonly string[]
  readonly organisation: { readonly id: string; readonly name: string; readonly made_at: string }
  readonly restricted: readonly string[]
  readonly leftOut: readonly string[]
  readonly onlyFor: ReadonlyMap<string, string>
  readonly rows: (table: Travels | 'person') => AsyncIterable<readonly MovingRow[]>
}
const atOnce = 500
const columnsOf = async (
  client: Connected,
  table: string,
  which: 'given' | 'made by the database' | 'counted up',
): Promise<readonly string[]> =>
  (
    await client.query({
      text: `select attname as name from pg_attribute where attrelid = $1::regclass and attnum > 0 and not attisdropped and ${{ given: "attgenerated = '' and attidentity = ''", 'made by the database': "(attgenerated <> '' or attidentity <> '')", 'counted up': "attidentity <> ''" }[which]} order by attnum`,
      values: [`public."${table}"`],
    })
  ).rows.map((r) => Schema.decodeUnknownSync(Named)(r).name)
export async function rowText(client: Connected, table: Travels): Promise<string> {
  const made = await columnsOf(client, table, 'made by the database')
  return `(to_jsonb(t)${made.map((name) => ` - '${name}'`).join('')})`
}
export const plainColumns = (client: Connected, table: string): Promise<readonly string[]> =>
  columnsOf(client, table, 'given')
export const readingOut = <T>(owner: string, organisation: string, use: (source: Source) => Promise<T>): Promise<T> =>
  onceConnected(
    owner,
    async (client) => {
      await client.query("set local timezone = 'UTC'")
      const asked = async <R>(
        schema: Schema.Codec<R, unknown>,
        text: string,
        values: readonly string[] = [organisation],
      ): Promise<readonly R[]> =>
        (await client.query({ text, values: [...values] })).rows.map((r) => Schema.decodeUnknownSync(schema)(r))
      const [its] = await asked(
        Schema.Struct({ id: Schema.String, name: Schema.String, made_at: Schema.String }),
        'select id, name, made_at::text from organisation where id = $1',
      )
      if (its === undefined) throw new CannotMove('not_here', `There is no organisation ${organisation} here`)
      const restricted = await asked(
        Artifact,
        'select id, gone from artifact where organisation_id = $1 and restricted order by id',
      )
      const uses = await asked(
        Use,
        'select u.source_id as source, (array_agg(u.artifact_id order by a.gone, a.id))[1] as artifact from source_use u join artifact a on a.organisation_id = u.organisation_id and a.id = u.artifact_id where u.organisation_id = $1 group by u.source_id having bool_and(a.restricted)',
      )
      async function* rows(table: Travels | 'person'): AsyncIterable<readonly MovingRow[]> {
        const [counted] = await columnsOf(client, table, 'counted up')
        const ownFile =
          table === 'artifact'
            ? 't.id'
            : table !== 'person' && (await plainColumns(client, table)).includes('artifact_id')
              ? 't.artifact_id'
              : 'null'
        const text =
          table === 'person'
            ? 'select to_jsonb(t)::text as row, null as artifact from person t where exists (select from member m where m.organisation_id = $1 and m.person_id = t.id)'
            : `select (${[await rowText(client, table), changedOnTheWay[table]].filter((part) => part !== undefined).join(' || ')})::text as row, ${ownFile} as artifact from "${table}" t where t.organisation_id = $1${counted === undefined ? '' : ` order by t."${counted}"`}`
        await client.query({ text: `declare going cursor for ${text}`, values: [organisation] })
        for (;;) {
          const some = (await client.query(`fetch ${atOnce} from going`)).rows.map((r) =>
            Schema.decodeUnknownSync(Row)(r),
          )
          if (some.length === 0) break
          yield some
        }
        await client.query('close going')
      }
      return use({
        organisation: its,
        migrations: (await asked(Named, 'select name from migration order by name', [])).map((m) => m.name),
        restricted: restricted.filter((a) => !a.gone).map((a) => a.id),
        leftOut: restricted.filter((a) => a.gone).map((a) => a.id),
        onlyFor: new Map(uses.map((u) => [u.source, u.artifact])),
        rows,
      })
    },
    'repeatable read',
  )
