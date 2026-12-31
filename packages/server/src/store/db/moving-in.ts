import { Effect, Schema, Stream } from 'effect'
import { onceConnected, type Connected } from './connected.ts'
import type { OutsideList } from './outside-list.ts'
import { writeOutside } from './taken-away.ts'
import { printOf } from './fresh.ts'
import { CannotMove, plainColumns, rowText, type MoveTrouble } from './moving-out.ts'
import { travels, type Travels } from './travelling.data.ts'

export interface Arriving {
  readonly archive: string
  readonly organisation: { readonly id: string; readonly name: string; readonly made_at: string }
  readonly openingPrint: string
  readonly receipt: string
}
export interface Batch {
  readonly table: Travels | 'person'
  readonly rows: readonly string[]
}
const Number_ = Schema.Struct({ n: Schema.Finite }),
  Here = Schema.Struct({
    closed_for: Schema.NullOr(Schema.String),
    archive: Schema.NullOr(Schema.String),
    receipt: Schema.NullOr(Schema.String),
    is_empty: Schema.Boolean,
  }),
  Named = Schema.Struct({ name: Schema.String })

const deleteAll = Effect.fn('deleteAll')(function* (
  client: Connected,
  organisation: string,
): Effect.fn.Return<void, MoveTrouble> {
  const { rows } = yield* client.query({
    text: "select count(*)::int as n from organisation where id = $1 and closed_for = 'deleting'",
    values: [organisation],
  })
  if (Schema.decodeUnknownSync(Number_)(rows[0]).n === 0) return
  yield* client.query({ text: "select door.open($1, '', '', '', '{}')", values: [organisation] })
  yield* client.query('select door.delete_organisation()')
})

export const isHere = (
  owner: string,
  { archive, organisation: { id, name } }: Pick<Arriving, 'archive' | 'organisation'>,
): Effect.Effect<string | undefined, MoveTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      const [row] = (yield* client.query({
        text: 'select o.closed_for, m.archive, m.receipt, not exists (select from artifact a where a.organisation_id = o.id) as is_empty from organisation o left join move_in m on m.organisation_id = o.id where o.id = $1',
        values: [id],
      })).rows
      if (row === undefined) return undefined
      const its = Schema.decodeUnknownSync(Here)(row)
      if (its.closed_for === null && its.is_empty) return undefined
      if (its.closed_for === 'arriving' && its.archive === archive && its.receipt !== null) return its.receipt
      return yield* new CannotMove({
        reason: 'here_already',
        message: `${name} is on this server already, from something else than this archive. Nothing was changed`,
      })
    }),
  )
export const loadRows = <E>(
  owner: string,
  arriving: Arriving,
  batches: Stream.Stream<Batch, E>,
): Effect.Effect<void, E | MoveTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      const { id, name, made_at: madeAt } = arriving.organisation,
        counted = (text: string, values: readonly unknown[] = []): Effect.Effect<number, MoveTrouble> =>
          Effect.gen(function* () {
            return Schema.decodeUnknownSync(Number_)((yield* client.query({ text, values: [...values] })).rows[0]).n
          })
      yield* client.query("set local timezone = 'UTC'")
      yield* client.query(
        'create temp table incoming (place bigint generated always as identity, name text not null, row jsonb not null) on commit drop',
      )
      yield* Stream.runForEach(batches, ({ table, rows }) =>
        client.query({
          text: 'insert into incoming (name, row) select $1, x::jsonb from unnest($2::text[]) x',
          values: [table, rows],
        }),
      )
      yield* client.query('create index on incoming (name)')
      if (
        (yield* counted(
          "select count(*)::int as n from incoming where name <> 'person' and row ->> 'organisation_id' is distinct from $1",
          [id],
        )) > 0
      )
        return yield* new CannotMove({
          reason: 'damaged',
          message: 'This archive holds rows of another organisation. Nothing was changed',
        })
      yield* client.query({
        text: "update organisation set closed_for = 'deleting', closed_at = now() where id = $1 and closed_for is null",
        values: [id],
      })
      yield* deleteAll(client, id)
      yield* client.query({
        text: 'insert into organisation (id, name, made_at) values ($1, $2, $3)',
        values: [id, name, madeAt],
      })
      yield* client.query(
        "insert into person (id, name, colour) select p.id, p.name, p.colour from incoming i cross join lateral jsonb_populate_record(null::person, i.row) p where i.name = 'person' on conflict (id) do nothing",
      )
      const inOrder = (yield* client.query('select name from door.in_order() order by place')).rows.map(
        (r) => Schema.decodeUnknownSync(Named)(r).name,
      )
      for (const table of inOrder.flatMap((one) => travels.filter((t) => t === one))) {
        const columns = (yield* plainColumns(client, table)).map((c) => `"${c}"`),
          text = yield* rowText(client, table)
        yield* client.query({
          text: `insert into "${table}" (${columns.join(', ')}) select ${columns.map((c) => `r.${c}`).join(', ')} from incoming i cross join lateral jsonb_populate_record(null::public."${table}", i.row) r where i.name = $1 order by i.place`,
          values: [table],
        })
        const missing = yield* counted(
          `select count(*)::int as n from ((select row from incoming where name = $1) except all (select ${text} from "${table}" t where t.organisation_id = $2)) x`,
          [table, id],
        )
        const more = yield* counted(
          `select ((select count(*) from "${table}" where organisation_id = $2) - (select count(*) from incoming where name = $1))::int as n`,
          [table, id],
        )
        if (missing !== 0 || more !== 0)
          return yield* new CannotMove({
            reason: 'damaged',
            message: `After reading, ${table} is not the same as in the archive (${missing} rows differ, ${more} too many). Nothing was changed`,
          })
      }
      yield* client.query({
        text: 'insert into move_in (organisation_id, archive, opening_print, receipt) values ($1, $2, $3, $4)',
        values: [id, arriving.archive, arriving.openingPrint, arriving.receipt],
      })
      yield* client.query({
        text: "update organisation set closed_at = now(), closed_for = 'arriving' where id = $1",
        values: [id],
      })
    }),
  )

export const openArrived = (
  owner: string,
  organisation: string,
  opening: string,
  outside: OutsideList,
): Effect.Effect<void, MoveTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      const Print = Schema.Struct({ closed_for: Schema.NullOr(Schema.String), opening_print: Schema.String }),
        [row] = (yield* client.query({
          text: 'select o.closed_for, m.opening_print from organisation o join move_in m on m.organisation_id = o.id where o.id = $1 for update of o',
          values: [organisation],
        })).rows
      if (row === undefined)
        return yield* new CannotMove({
          reason: 'not_here',
          message: `No archive of ${organisation} was read on this server`,
        })
      const its = Schema.decodeUnknownSync(Print)(row)
      if (its.opening_print !== printOf(opening.trim()))
        return yield* new CannotMove({
          reason: 'wrong_code',
          message: 'This is not the opening code. The old server shows it after it has closed. Nothing was changed',
        })
      if (its.closed_for === null) return
      if (its.closed_for !== 'arriving')
        return yield* new CannotMove({
          reason: 'closed',
          message: 'This organisation is closed for another reason. Nothing was changed',
        })
      yield* client.query({ text: 'select door.reopen($1, now())', values: [organisation] })
      yield* client.query({
        text: 'update move_in set opened_at = now() where organisation_id = $1',
        values: [organisation],
      })
      yield* writeOutside(client, outside)
    }),
  )
export const forgetArrived = (owner: string, organisation: string): Effect.Effect<void, MoveTrouble> =>
  onceConnected(owner, (client) =>
    Effect.gen(function* () {
      const { rowCount } = yield* client.query({
        text: "update organisation set closed_for = 'deleting' where id = $1 and closed_for = 'arriving'",
        values: [organisation],
      })
      const { rows } = yield* client.query({
        text: "select count(*)::int as n from organisation where id = $1 and closed_for is distinct from 'deleting'",
        values: [organisation],
      })
      if (Schema.decodeUnknownSync(Number_)(rows[0]).n > 0)
        return yield* new CannotMove({
          reason: 'here_already',
          message: 'Only an organisation that has arrived and was never opened can be forgotten. Nothing was changed',
        })
      if (rowCount === 1) yield* deleteAll(client, organisation)
    }),
  )
