import type { Connected } from './connected.ts'
import { Result, Schema } from 'effect'
import { date, readAs } from '@office/core'
import { FairLine, type Shares } from './fair-line.ts'
import { queries } from './postgres.ts'
import { Sessions } from './open-pool.ts'
import type { OutsideList } from './outside-list.ts'
import { writeOutside } from './taken-away.ts'
import type { Ask, Query, Tell, Value, Values } from './table.ts'

export interface Addresses {
  readonly app: string
  readonly door: string
  readonly work: string
  readonly news: string
}
export interface Transaction {
  readonly all: <Name extends string, Row>(ask: Ask<Name, Row>, values: Values<Name>) => Promise<readonly Row[]>
  readonly one: <Name extends string, Row>(ask: Ask<Name, Row>, values: Values<Name>) => Promise<Row | undefined>
  readonly tell: <Name extends string>(tell: Tell<Name>, values: Values<Name>) => Promise<number>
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
  readonly of: (key: string) => Promise<Visitor>
  readonly behind: (database: Database, addressKey: string) => Promise<Visitor>
  readonly begins: (tx: Transaction) => Promise<void>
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

export class DoorShut extends Error {
  readonly reason: string
  readonly names: string
  constructor(said: string) {
    super(said)
    const [reason = said, ...names] = said.split(':')
    this.reason = reason
    this.names = names.join(':')
  }
}
const Coded = Schema.Struct({ code: Schema.optional(Schema.String), message: Schema.String })
const said = (error: unknown): { readonly code: string; readonly message: string } => {
  const read = readAs(Coded, error)
  return { code: Result.getOrUndefined(read)?.code ?? '', message: Result.getOrUndefined(read)?.message ?? '' }
}
export const isClash = (error: unknown): boolean => ['40P01', '40001', '23505'].includes(said(error).code)
const explained = (error: unknown): unknown =>
  said(error).code === 'P0001' ? new DoorShut(said(error).message) : error
export class CommitUnknown extends Error {}
export class NotConnected extends Error {}

const Revocation = Schema.Struct({ marked: Schema.NullOr(Schema.Boolean) })
async function tookAway(client: Connected): Promise<boolean> {
  const { rows } = await client.query("select current_setting('office.taken_away', true) = 'yes' as marked")
  return Schema.decodeUnknownSync(Revocation)(rows[0]).marked === true
}
const ordered = <Name extends string>(query: Query<Name>, values: Values<Name>): readonly Value[] =>
  query.names.map((name) => values[name])

function transaction(client: Connected): Transaction {
  const run = <Name extends string>(query: Query<Name>, values: Values<Name>) =>
    client.query({ text: query.text, values: ordered(query, values) }).catch((error: unknown) => {
      throw explained(error)
    })
  const all: Transaction['all'] = async (ask, values) =>
    (await run(ask.run, values)).rows.map((row) => Schema.decodeUnknownSync(ask.gives)(row))
  return {
    all,
    one: async (ask, values) => (await all(ask, values))[0],
    tell: async (tell, values) => (await run(tell.run, values)).rowCount ?? 0,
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
  as<T>(key: string, run: (tx: Transaction, who: Entered) => Promise<T>): Promise<T> {
    return this.#through(key, () => this.#greeter.of(key), run)
  }
  withAddress<T>(key: string, run: (tx: Transaction, who: Entered) => Promise<T>): Promise<T> {
    return this.#through(key, () => this.#greeter.behind(this, key), run)
  }
  holderOf(key: string): Holder | undefined {
    return this.#holders.get(key)
  }
  async #through<T>(
    key: string,
    ask: () => Promise<Visitor>,
    run: (tx: Transaction, who: Entered) => Promise<T>,
  ): Promise<T> {
    const visitor = await ask(),
      { organisation, person } = visitor,
      done = await this.#line.turn([organisation.id, person.id, key])
    try {
      return await this.#within(this.#app, async (client) => {
        const entered = await client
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
          .catch((error: unknown) => {
            throw explained(error)
          })
        const who = Schema.decodeUnknownSync(Entered)(entered.rows[0])
        this.#remember(key, who)
        const tx = transaction(client)
        if (who.is_new) await this.#greeter.begins(tx)
        return run(tx, who)
      })
    } finally {
      done()
    }
  }
  atTheDoor<T>(run: (tx: Transaction) => Promise<T>): Promise<T> {
    return this.#within(this.#door, (client) => run(transaction(client)))
  }
  onceAtTheDoor<T>(ask: (tx: Transaction) => Promise<T>): Promise<T> {
    return this.#within(this.#door, (client) => ask(transaction(client)), true)
  }
  stillThere(): Promise<void> {
    return this.#within(this.#door, async (client) => {
      await client.query('select 1')
    })
  }
  cleanUp(): Promise<void> {
    return this.#within(this.#work, async (client) => {
      await client.query('select door.clean_up()')
    })
  }
  whoUses(days: number): Promise<readonly Use[]> {
    return this.#within(this.#work, async (client) =>
      Schema.decodeUnknownSync(Schema.Array(Use))(
        (await client.query({ text: 'select * from door.who_uses($1)', values: [days] })).rows,
      ),
    )
  }
  stoppedTyping(organisation: string, file: string, holds: readonly string[]): Promise<void> {
    return this.#within(this.#work, async (client) => {
      await client.query({ text: 'select door.stopped_typing($1, $2, $3)', values: [organisation, file, holds] })
    })
  }
  letGo(server: string): Promise<void> {
    return this.#within(this.#work, async (client) => {
      await client.query({ text: 'select door.let_go($1)', values: [server] })
    })
  }
  nextJob(kinds: readonly string[]): Promise<Taken | undefined> {
    return this.#within(this.#work, async (client) => {
      const [row] = (await client.query({ text: 'select * from door.next_job($1)', values: [kinds] })).rows
      return row === undefined ? undefined : Schema.decodeUnknownSync(Taken)(row)
    })
  }
  onWith<T>(job: Taken, run: (tx: Transaction) => Promise<T>): Promise<T> {
    return this.#within(this.#work, async (client) => {
      await client
        .query({ text: 'select door.go_on($1, $2, $3)', values: [job.organisation_id, job.id, job.claim] })
        .catch((error: unknown) => {
          throw explained(error)
        })
      return run(transaction(client))
    })
  }
  finish(job: Taken): Promise<void> {
    return this.#within(this.#work, async (client) => {
      await client.query({
        text: 'select door.finish_job($1, $2, $3)',
        values: [job.organisation_id, job.id, job.claim],
      })
    })
  }
  async close(): Promise<void> {
    this.#closed = true
    await Promise.all([this.#app.close(), this.#door.close(), this.#work.close()])
  }

  #remember(key: string, { organisation_id: organisation, person_id: person, requests }: Entered): void {
    this.#holders.delete(key)
    this.#holders.set(key, { organisation, person, requests: requests ?? undefined })
    for (const oldest of this.#holders.keys()) {
      if (this.#holders.size <= mostHolders) break
      this.#holders.delete(oldest)
    }
  }
  async #within<T>(pool: Sessions, run: (client: Connected) => Promise<T>, isOneStatement = false): Promise<T> {
    const reserved = await pool.reserve().catch((error: unknown) => {
      throw new NotConnected('The database gave no connection, so nothing was begun', { cause: error })
    })
    const client = queries(reserved.client),
      report = this.#report
    let broken = false,
      ending = false
    try {
      if (isOneStatement) return await run(client)
      await client.query('begin')
      const result = await run(client)
      if (this.#outside !== undefined && (await tookAway(client))) await writeOutside(client, this.#outside)
      ending = true
      await client.query('commit')
      return result
    } catch (error) {
      if (ending) {
        broken = true
        throw new CommitUnknown('The database did not say whether it saved this', { cause: error })
      }
      await client.query('rollback').catch((second: unknown) => {
        broken = true
        report(second)
      })
      throw error
    } finally {
      await reserved.release(broken).catch(report)
    }
  }
}
