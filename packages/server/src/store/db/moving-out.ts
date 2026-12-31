import type { DatabaseTrouble } from './trouble.ts'
import { Effect, Schema, Stream } from 'effect'
import { date } from '@office/core'
import { onceConnected, type Connected } from './connected.ts'
import type { OutsideList } from './outside-list.ts'
import { writeOutside } from './taken-away.ts'
import { changedOnTheWay, type Travels } from './travelling.data.ts'

export type MoveTrouble = DatabaseTrouble | CannotMove
export class CannotMove extends Schema.TaggedError<CannotMove>()('CannotMove', {
  message: Schema.String,
  reason: Schema.Literals([
    'how',
    'not_here',
    'here_already',
    'not_asked',
    'not_yet',
    'still_working',
    'closed',
    'has_moved',
    'not_moving',
    'no_archive',
    'wrong_receipt',
    'wrong_code',
    'damaged',
    'other_version',
  ]),
}) {}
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
const standing = Effect.fn('standing')(function* (
  client: Connected,
  organisation: string,
): Effect.fn.Return<Standing, MoveTrouble> {
  const { rows } = yield* client.query({
    text: 'select o.name, o.made_at::text, o.closed_for, m.code, m.goes_from, m.goes_from > now() as waits, m.archive, m.opening, m.receipt from organisation o left join move_out m on m.organisation_id = o.id where o.id = $1 for update of o',
    values: [organisation],
  })
  if (rows.length === 0)
    return yield* new CannotMove({ reason: 'not_here', message: `There is no organisation ${organisation} here` })
  return Schema.decodeUnknownSync(Standing)(rows[0])
})
const inWords = (at: Date): string => at.toISOString().slice(0, 16).replace('T', ' ')
export const beginCopying = (
  owner: string,
  organisation: string,
): Effect.Effect<{ readonly code: string }, MoveTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      yield* client.query("set local lock_timeout = '60s'")
      yield* client
        .query({ text: "select pg_advisory_xact_lock(hashtextextended('open ' || $1, 0))", values: [organisation] })
        .pipe(
          Effect.mapError((error) =>
            error.code === '55P03'
              ? new CannotMove({
                  reason: 'still_working',
                  message: 'Somebody is still working. Nothing was changed. Try again in a minute',
                })
              : error,
          ),
        )
      const its = yield* standing(client, organisation)
      if (its.code === null || its.goes_from === null)
        return yield* new CannotMove({
          reason: 'not_asked',
          message: `No administrator of ${its.name} has asked for a move. They do that on the page /organisation/move`,
        })
      if (its.waits === true)
        return yield* new CannotMove({
          reason: 'not_yet',
          message: `${its.name} can move from ${inWords(its.goes_from)} UTC on. Until then the owners of restricted files can decide what happens to them`,
        })
      if (its.closed_for !== null && its.closed_for !== 'copying')
        return yield* new CannotMove({
          reason: 'closed',
          message: `${its.name} is closed here already. Nothing was changed`,
        })
      yield* client.query({
        text: "update organisation set closed_at = coalesce(closed_at, now()), closed_for = 'copying' where id = $1",
        values: [organisation],
      })
      return { code: its.code }
    }),
  )
export const keepSecrets = (
  owner: string,
  organisation: string,
  { archive, opening, receipt }: { readonly archive: string; readonly opening: string; readonly receipt: string },
): Effect.Effect<unknown, MoveTrouble> =>
  onceConnected(owner, (client) =>
    client.query({
      text: 'update move_out set archive = $2, opening = $3, receipt = $4 where organisation_id = $1',
      values: [organisation, archive, opening, receipt],
    }),
  )
export const openAgain = (owner: string, organisation: string): Effect.Effect<void, MoveTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      const its = yield* standing(client, organisation)
      if (its.closed_for === 'moved')
        return yield* new CannotMove({
          reason: 'has_moved',
          message: `${its.name} has moved, and its new server may be open. It cannot be opened here again`,
        })
      if (its.closed_for !== 'copying')
        return yield* new CannotMove({
          reason: 'not_moving',
          message: `${its.name} is not being moved. Nothing was changed`,
        })
      yield* client.query({
        text: 'update move_out set archive = null, opening = null, receipt = null where organisation_id = $1',
        values: [organisation],
      })
      yield* client.query({ text: 'select door.reopen($1, now())', values: [organisation] })
    }),
  )
export const closeForGood = (
  owner: string,
  organisation: string,
  receipt: string,
  outside: OutsideList,
): Effect.Effect<string, MoveTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      const its = yield* standing(client, organisation)
      if (its.opening === null || its.receipt === null || (its.closed_for !== 'copying' && its.closed_for !== 'moved'))
        return yield* new CannotMove({
          reason: 'no_archive',
          message: `There is no finished archive of ${its.name}. Make it first`,
        })
      if (its.receipt !== receipt.trim())
        return yield* new CannotMove({
          reason: 'wrong_receipt',
          message:
            'This is not the receipt of the last archive. The new server shows it after it has read that archive completely. Nothing was changed',
        })
      for (const text of [
        'update upload set ends_at = now() where organisation_id = $1 and ends_at > now()',
        'update export set ends_at = now() where organisation_id = $1 and ends_at > now()',
        "update organisation set closed_at = case when closed_for = 'moved' then closed_at else now() end, closed_for = 'moved' where id = $1",
      ])
        yield* client.query({ text, values: [organisation] })
      yield* writeOutside(client, outside)
      return its.opening
    }),
  )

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
  readonly rows: (table: Travels | 'person') => Stream.Stream<readonly MovingRow[], MoveTrouble>
}
const atOnce = 500
const columnsOf = Effect.fn('columnsOf')(function* (
  client: Connected,
  table: string,
  which: 'given' | 'made by the database' | 'counted up',
): Effect.fn.Return<readonly string[], MoveTrouble> {
  return (yield* client.query({
    text: `select attname as name from pg_attribute where attrelid = $1::regclass and attnum > 0 and not attisdropped and ${{ given: "attgenerated = '' and attidentity = ''", 'made by the database': "(attgenerated <> '' or attidentity <> '')", 'counted up': "attidentity <> ''" }[which]} order by attnum`,
    values: [`public."${table}"`],
  })).rows.map((r) => Schema.decodeUnknownSync(Named)(r).name)
})
export const rowText = Effect.fn('rowText')(function* (
  client: Connected,
  table: Travels,
): Effect.fn.Return<string, MoveTrouble> {
  const made = yield* columnsOf(client, table, 'made by the database')
  return `(to_jsonb(t)${made.map((name) => ` - '${name}'`).join('')})`
})
export const plainColumns = (client: Connected, table: string): Effect.Effect<readonly string[], MoveTrouble> =>
  columnsOf(client, table, 'given')
export const readingOut = <T, E>(
  owner: string,
  organisation: string,
  use: (source: Source) => Effect.Effect<T, E>,
): Effect.Effect<T, E | MoveTrouble> =>
  onceConnected(
    owner,
    (client) =>
      Effect.gen(function* () {
        yield* client.query("set local timezone = 'UTC'")
        const asked = <R>(
          schema: Schema.Codec<R, unknown>,
          text: string,
          values: readonly string[] = [organisation],
        ): Effect.Effect<readonly R[], MoveTrouble> =>
          Effect.gen(function* () {
            return (yield* client.query({ text, values: [...values] })).rows.map((r) =>
              Schema.decodeUnknownSync(schema)(r),
            )
          })
        const [its] = yield* asked(
          Schema.Struct({ id: Schema.String, name: Schema.String, made_at: Schema.String }),
          'select id, name, made_at::text from organisation where id = $1',
        )
        if (its === undefined)
          return yield* new CannotMove({ reason: 'not_here', message: `There is no organisation ${organisation} here` })
        const restricted = yield* asked(
          Artifact,
          'select id, gone from artifact where organisation_id = $1 and restricted order by id',
        )
        const uses = yield* asked(
          Use,
          'select u.source_id as source, (array_agg(u.artifact_id order by a.gone, a.id))[1] as artifact from source_use u join artifact a on a.organisation_id = u.organisation_id and a.id = u.artifact_id where u.organisation_id = $1 group by u.source_id having bool_and(a.restricted)',
        )
        const rows = (table: Travels | 'person'): Stream.Stream<readonly MovingRow[], MoveTrouble> =>
          Stream.unwrap(
            Effect.gen(function* () {
              const [counted] = yield* columnsOf(client, table, 'counted up')
              const ownFile =
                table === 'artifact'
                  ? 't.id'
                  : table !== 'person' && (yield* plainColumns(client, table)).includes('artifact_id')
                    ? 't.artifact_id'
                    : 'null'
              const text =
                table === 'person'
                  ? 'select to_jsonb(t)::text as row, null as artifact from person t where exists (select from member m where m.organisation_id = $1 and m.person_id = t.id)'
                  : `select (${[yield* rowText(client, table), changedOnTheWay[table]].filter((part) => part !== undefined).join(' || ')})::text as row, ${ownFile} as artifact from "${table}" t where t.organisation_id = $1${counted === undefined ? '' : ` order by t."${counted}"`}`
              yield* client.query({ text: `declare going cursor for ${text}`, values: [organisation] })

              return Stream.fromEffectRepeat(
                Effect.map(client.query(`fetch ${atOnce} from going`), ({ rows: some }) =>
                  some.map((r) => Schema.decodeUnknownSync(Row)(r)),
                ),
              ).pipe(
                Stream.takeWhile((some) => some.length > 0),
                Stream.concat(Stream.fromEffectDrain(client.query('close going'))),
              )
            }),
          )
        return yield* use({
          organisation: its,
          migrations: (yield* asked(Named, 'select name from migration order by name', [])).map((m) => m.name),
          restricted: restricted.filter((a) => !a.gone).map((a) => a.id),
          leftOut: restricted.filter((a) => a.gone).map((a) => a.id),
          onlyFor: new Map(uses.map((u) => [u.source, u.artifact])),
          rows,
        })
      }),
    'repeatable read',
  )
