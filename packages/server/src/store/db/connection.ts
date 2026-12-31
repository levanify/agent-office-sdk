import type { Connected } from './connected.ts'
import { Effect, Schema } from 'effect'
import { date } from '@office/core'
import { FairLine, type Shares } from './fair-line.ts'
import { queries } from './postgres.ts'
import { Sessions } from './open-pool.ts'
import type { OutsideList } from './outside-list.ts'
import { writeOutside } from './taken-away.ts'
import {
  CommitUnknown,
  doorShut,
  NotConnected,
  reporting,
  type DatabaseError,
  type DatabaseTrouble,
  type DoorShut,
} from './trouble.ts'
import type { Ask, Query, Tell, Value, Values } from './table.ts'

export interface Addresses {
  readonly app: string
  readonly door: string
  readonly work: string
  readonly news: string
}
export interface Transaction {
  readonly all: <Name extends string, Row>(
    ask: Ask<Name, Row>,
    values: Values<Name>,
  ) => Effect.Effect<readonly Row[], DatabaseTrouble>
  readonly one: <Name extends string, Row>(
    ask: Ask<Name, Row>,
    values: Values<Name>,
  ) => Effect.Effect<Row | undefined, DatabaseTrouble>
  readonly tell: <Name extends string>(tell: Tell<Name>, values: Values<Name>) => Effect.Effect<number, DatabaseTrouble>
}
export const Entered = Schema.Struct({
  organisation_id: Schema.String,
  organisation: Schema.String,
  person_id: Schema.String,
  person: Schema.String,
  colour: Schema.String,
  session_id: Schema.String,
  app: Schema.String,
  app_name: Schema.String,
  kind: Schema.Literals(['web', 'agent']),
  only_reads: Schema.Boolean,
  administrator: Schema.Boolean,
  own: Schema.String,
  generation: Schema.String,
  is_new: Schema.Boolean,
  plan: Schema.NullOr(Schema.String),
  plan_ends_at: Schema.NullOr(date),
  requests: Schema.NullOr(Schema.Finite),
})
export type Entered = typeof Entered.Type
interface Named {
  readonly id: string
  readonly name: string
}
export interface Visitor {
  readonly organisation: Named
  readonly belongs: boolean
  readonly person: Named
  readonly own: string
  readonly principals: readonly string[]
  readonly app: string
  readonly appName: string
  readonly kind: 'web' | 'agent'
  readonly onlyReads: boolean
  readonly administrator: boolean
}
export interface Greeter {
  readonly of: (key: string) => Effect.Effect<Visitor, DatabaseTrouble>
  readonly behind: (database: Database, addressKey: string) => Effect.Effect<Visitor, DatabaseTrouble>
  readonly begins: (tx: Transaction) => Effect.Effect<void, DatabaseTrouble>
}
export const Use = Schema.Struct({
  organisation: Schema.String,
  app: Schema.String,
  action: Schema.String,
  door: Schema.Literals(['http', 'mcp']),
  version: Schema.String,
  last_on: Schema.String,
})
export type Use = typeof Use.Type
export const Taken = Schema.Struct({
  id: Schema.String,
  what: Schema.String,
  about: Schema.String,
  asked: Schema.Unknown,
  claim: Schema.String,
  organisation_id: Schema.String,
})
export type Taken = typeof Taken.Type

export interface Holder {
  readonly organisation: string
  readonly person: string
  readonly requests: number | undefined
}
const mostHolders = 20_000

const explained = (error: DatabaseError): DatabaseError | DoorShut =>
  error.code === 'P0001' ? doorShut(error.message) : error

const Revocation = Schema.Struct({ marked: Schema.NullOr(Schema.Boolean) })
const tookAway = Effect.fn('tookAway')(function* (client: Connected): Effect.fn.Return<boolean, DatabaseTrouble> {
  const { rows } = yield* client.query("select current_setting('office.taken_away', true) = 'yes' as marked")
  return Schema.decodeUnknownSync(Revocation)(rows[0]).marked === true
})
const ordered = <Name extends string>(query: Query<Name>, values: Values<Name>): readonly Value[] =>
  query.names.map((name) => values[name])

function transaction(client: Connected): Transaction {
  const run = <Name extends string>(query: Query<Name>, values: Values<Name>) =>
    client.query({ text: query.text, values: ordered(query, values) }).pipe(Effect.mapError(explained))
  const all: Transaction['all'] = (ask, values) =>
    Effect.map(run(ask.run, values), ({ rows }) => rows.map((row) => Schema.decodeUnknownSync(ask.gives)(row)))
  return {
    all,
    one: (ask, values) => Effect.map(all(ask, values), ([first]) => first),
    tell: (tell, values) => Effect.map(run(tell.run, values), ({ rowCount }) => rowCount ?? 0),
  }
}

export class Database {
  readonly #app: Sessions
  readonly #door: Sessions
  readonly #work: Sessions
  readonly #report: (error: unknown) => void
  readonly #line: FairLine
  readonly #outside: OutsideList | undefined
  readonly #greeter: Greeter
  readonly #holders = new Map<string, Holder>()
  #closed = false
  constructor(
    at: Omit<Addresses, 'news'>,
    report: (error: unknown) => void,
    shares: Shares,
    greeter: Greeter,
    outside?: OutsideList,
    { door, work }: { readonly door: number; readonly work: number } = { door: 4, work: 3 },
  ) {
    this.#greeter = greeter
    this.#outside = outside
    this.#line = new FairLine(shares)
    this.#report = report
    const lost = (error: Error): void => {
      if (!this.#closed) report(error)
    }
    this.#app = new Sessions(at.app, 'app', shares.all, lost)
    this.#door = new Sessions(at.door, 'door', door, lost)
    this.#work = new Sessions(at.work, 'work', work, lost)
  }
  as<T, E>(
    key: string,
    run: (tx: Transaction, who: Entered) => Effect.Effect<T, E>,
  ): Effect.Effect<T, E | DatabaseTrouble> {
    return this.#through(key, this.#greeter.of(key), run)
  }
  withAddress<T, E>(
    key: string,
    run: (tx: Transaction, who: Entered) => Effect.Effect<T, E>,
  ): Effect.Effect<T, E | DatabaseTrouble> {
    return this.#through(key, this.#greeter.behind(this, key), run)
  }
  holderOf(key: string): Holder | undefined {
    return this.#holders.get(key)
  }
  #through<T, E>(
    key: string,
    ask: Effect.Effect<Visitor, DatabaseTrouble>,
    run: (tx: Transaction, who: Entered) => Effect.Effect<T, E>,
  ): Effect.Effect<T, E | DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      const visitor = yield* ask,
        { organisation, person } = visitor
      return yield* Effect.acquireUseRelease(
        this.#line.turn([organisation.id, person.id, key]),
        () => this.#entered(key, visitor, run),
        (done) => done,
      )
    })
  }
  #entered<T, E>(
    key: string,
    visitor: Visitor,
    run: (tx: Transaction, who: Entered) => Effect.Effect<T, E>,
  ): Effect.Effect<T, E | DatabaseTrouble> {
    const { organisation, person } = visitor
    return this.#within(this.#app, (client) =>
      Effect.gen({ self: this }, function* () {
        const entered = yield* client
          .query({
            text: 'select * from door.enter($1, $2, $3, $4, $5, $6, array(select jsonb_array_elements_text($7::text::jsonb)), $8, $9, $10, $11, $12)',
            values: [
              organisation.id,
              organisation.name,
              visitor.belongs,
              person.id,
              person.name,
              visitor.own,
              JSON.stringify(visitor.principals),
              visitor.app,
              visitor.appName,
              visitor.kind,
              visitor.onlyReads,
              visitor.administrator,
            ],
          })
          .pipe(Effect.mapError(explained))
        const who = Schema.decodeUnknownSync(Entered)(entered.rows[0])
        this.#remember(key, who)
        const tx = transaction(client)
        if (who.is_new) yield* this.#greeter.begins(tx)
        return yield* run(tx, who)
      }),
    )
  }
  atTheDoor<T, E>(run: (tx: Transaction) => Effect.Effect<T, E>): Effect.Effect<T, E | DatabaseTrouble> {
    return this.#within(this.#door, (client) => run(transaction(client)))
  }
  onceAtTheDoor<T, E>(ask: (tx: Transaction) => Effect.Effect<T, E>): Effect.Effect<T, E | DatabaseTrouble> {
    return this.#within(this.#door, (client) => ask(transaction(client)), true)
  }
  stillThere(): Effect.Effect<void, DatabaseTrouble> {
    return this.#within(this.#door, (client) => Effect.asVoid(client.query('select 1')))
  }
  cleanUp(): Effect.Effect<void, DatabaseTrouble> {
    return this.#within(this.#work, (client) => Effect.asVoid(client.query('select door.clean_up()')))
  }
  whoUses(days: number): Effect.Effect<readonly Use[], DatabaseTrouble> {
    return this.#within(this.#work, (client) =>
      Effect.map(client.query({ text: 'select * from door.who_uses($1)', values: [days] }), ({ rows }) =>
        Schema.decodeUnknownSync(Schema.Array(Use))(rows),
      ),
    )
  }
  stoppedTyping(
    organisation: string,
    file: string,
    holds: readonly string[],
  ): Effect.Effect<void, DatabaseTrouble> {
    return this.#within(this.#work, (client) =>
      Effect.asVoid(
        client.query({ text: 'select door.stopped_typing($1, $2, $3)', values: [organisation, file, holds] }),
      ),
    )
  }
  letGo(server: string): Effect.Effect<void, DatabaseTrouble> {
    return this.#within(this.#work, (client) =>
      Effect.asVoid(client.query({ text: 'select door.let_go($1)', values: [server] })),
    )
  }
  nextJob(kinds: readonly string[]): Effect.Effect<Taken | undefined, DatabaseTrouble> {
    return this.#within(this.#work, (client) =>
      Effect.map(client.query({ text: 'select * from door.next_job($1)', values: [kinds] }), ({ rows: [row] }) =>
        row === undefined ? undefined : Schema.decodeUnknownSync(Taken)(row),
      ),
    )
  }
  onWith<T, E>(
    job: Taken,
    run: (tx: Transaction) => Effect.Effect<T, E>,
  ): Effect.Effect<T, E | DatabaseTrouble> {
    return this.#within(this.#work, (client) =>
      client
        .query({ text: 'select door.go_on($1, $2, $3)', values: [job.organisation_id, job.id, job.claim] })
        .pipe(
          Effect.mapError(explained),
          Effect.andThen(() => run(transaction(client))),
        ),
    )
  }
  finish(job: Taken): Effect.Effect<void, DatabaseTrouble> {
    return this.#within(this.#work, (client) =>
      Effect.asVoid(
        client.query({
          text: 'select door.finish_job($1, $2, $3)',
          values: [job.organisation_id, job.id, job.claim],
        }),
      ),
    )
  }
  close(): Effect.Effect<void, DatabaseTrouble> {
    return Effect.suspend(() => {
      this.#closed = true
      return Effect.all([this.#app.close, this.#door.close, this.#work.close], {
        concurrency: 'unbounded',
        discard: true,
      })
    })
  }

  #remember(key: string, { organisation_id: organisation, person_id: person, requests }: Entered): void {
    this.#holders.delete(key)
    this.#holders.set(key, { organisation, person, requests: requests ?? undefined })
    for (const oldest of this.#holders.keys()) {
      if (this.#holders.size <= mostHolders) break
      this.#holders.delete(oldest)
    }
  }
  #within<T, E>(
    pool: Sessions,
    run: (client: Connected) => Effect.Effect<T, E>,
    isOneStatement = false,
  ): Effect.Effect<T, E | DatabaseTrouble> {
    const report = reporting(this.#report)
    return Effect.suspend(() => {
      let broken = false
      const work = (client: Connected): Effect.Effect<T, E | DatabaseTrouble> =>
        Effect.gen({ self: this }, function* () {
          if (isOneStatement) return yield* run(client)
          const result = yield* Effect.gen({ self: this }, function* () {
            yield* client.query('begin')
            const done = yield* run(client)
            if (this.#outside !== undefined && (yield* tookAway(client))) yield* writeOutside(client, this.#outside)
            return done
          }).pipe(
            Effect.onError(() =>
              client.query('rollback').pipe(
                Effect.onError(() =>
                  Effect.sync(() => {
                    broken = true
                  }),
                ),
                report,
              ),
            ),
          )
          yield* Effect.uninterruptible(client.query('commit')).pipe(
            Effect.mapError((cause) => {
              broken = true
              return new CommitUnknown({ message: 'The database did not say whether it saved this', cause })
            }),
          )
          return result
        })
      return Effect.acquireUseRelease(
        Effect.mapError(
          pool.reserve,
          (cause) =>
            new NotConnected({ message: 'The database gave no connection, so nothing was begun', cause }),
        ),
        ({ client }) => work(queries(client)),
        ({ release }) => report(Effect.suspend(() => release(broken))),
      )
    })
  }
}
