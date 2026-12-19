import { Pool, type PoolClient } from 'pg'
import { createHash } from 'node:crypto'
import { z } from 'zod'
import { FairLine, type Shares } from './fair-line.ts'
import type { OutsideList } from './outside-list.ts'
import { writeOutside } from './taken-away.ts'
import type { Ask, Query, Tell, Value, Values } from './table.ts'

export interface Addresses { readonly app: string; readonly door: string; readonly work: string }
export interface Transaction {
  readonly all: <Name extends string, Row>(ask: Ask<Name, Row>, values: Values<Name>) => Promise<readonly Row[]>
  readonly one: <Name extends string, Row>(ask: Ask<Name, Row>, values: Values<Name>) => Promise<Row | undefined>
  readonly tell: <Name extends string>(tell: Tell<Name>, values: Values<Name>) => Promise<number>
}
export const Entered = z.object({
  organisation_id: z.string(), organisation: z.string(), person_id: z.string(), person: z.string(), colour: z.string(), session_id: z.string(), app: z.string(), app_name: z.string(),
  kind: z.enum(['web', 'agent', 'application']), only_reads: z.boolean(), resource: z.string(), administrator: z.boolean(), generation: z.string(), ends_at: z.date(),
  plan: z.string().nullable(), plan_ends_at: z.date().nullable(), requests: z.number().nullable(),
}).readonly()
export type Entered = z.infer<typeof Entered>
export const Use = z.object({ organisation: z.string(), app: z.string(), action: z.string(), door: z.enum(['http', 'mcp']), version: z.string(), last_on: z.string() }).readonly()
export type Use = z.infer<typeof Use>
export const Taken = z.object({ id: z.string(), what: z.string(), about: z.string(), asked: z.unknown(), claim: z.string(), organisation_id: z.string(), session_id: z.string().nullable() }).readonly()
export type Taken = z.infer<typeof Taken>

export interface Holder { readonly organisation: string; readonly person: string; readonly requests: number | undefined }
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
const Coded = z.object({ code: z.string().optional(), message: z.string() })
const said = (error: unknown): { readonly code: string; readonly message: string } => {
  const read = Coded.safeParse(error)
  return { code: read.data?.code ?? '', message: read.data?.message ?? '' }
}
export const isClash = (error: unknown): boolean => ['40P01', '40001', '23505'].includes(said(error).code)
const explained = (error: unknown): unknown => (said(error).code === 'P0001' ? new DoorShut(said(error).message) : error)
export class CommitUnknown extends Error {}
export class NotConnected extends Error {}

const nameOf = (text: string): string => createHash('sha256').update(text).digest('base64url').slice(0, 40)
const ordered = <Name extends string>(query: Query<Name>, values: Values<Name>): readonly Value[] => query.names.map((name) => values[name])

function transaction(client: PoolClient): Transaction {
  const run = <Name extends string>(query: Query<Name>, values: Values<Name>) =>
    client.query({ name: nameOf(query.text), text: query.text, values: ordered(query, values) }).catch((error: unknown) => { throw explained(error) })
  const all: Transaction['all'] = async (ask, values) => (await run(ask.run, values)).rows.map((row) => ask.gives.parse(row))
  return { all, one: async (ask, values) => (await all(ask, values))[0], tell: async (tell, values) => (await run(tell.run, values)).rowCount ?? 0 }
}

export class Database {
  readonly #app: Pool
  readonly #door: Pool
  readonly #work: Pool
  readonly #report: (error: unknown) => void
  readonly #line: FairLine
  readonly #outside: OutsideList | undefined
  readonly #taking = new Set<PoolClient>()
  readonly #holders = new Map<string, Holder>()
  #closed = false
  constructor(at: Addresses, report: (error: unknown) => void, shares: Shares, outside?: OutsideList) {
    this.#outside = outside
    this.#line = new FairLine(shares)
    this.#report = report
    const open = (connectionString: string, max: number): Pool => {
      const pool = new Pool({ connectionString, max, idleTimeoutMillis: 10_000, connectionTimeoutMillis: 15_000 })
      const lost = (error: Error): void => { if (!this.#closed) report(error) }, alreadyReported = (): void => undefined
      pool.on('connect', (client) => { client.on('error', lost); client.on('notice', ({ message }) => { if (message === 'taken_away') this.#taking.add(client) }) })
      pool.on('error', alreadyReported)
      return pool
    }
    this.#app = open(at.app, shares.all)
    this.#door = open(at.door, 4)
    this.#work = open(at.work, 3)
  }
  as<T>(key: string, run: (tx: Transaction, who: Entered) => Promise<T>): Promise<T> { return this.#through('enter', key, run) }
  withAddress<T>(key: string, run: (tx: Transaction, who: Entered) => Promise<T>): Promise<T> { return this.#through('enter_with', key, run) }
  holderOf(key: string): Holder | undefined { return this.#holders.get(key) }
  async #through<T>(door: 'enter' | 'enter_with', key: string, run: (tx: Transaction, who: Entered) => Promise<T>): Promise<T> {
    const { organisation = '', person = '' } = this.#holders.get(key) ?? {}, done = await this.#line.turn([organisation, person, key])
    try { return await this.#within(this.#app, async (client) => {
      const entered = await client.query({ name: door, text: `select * from door.${door}($1)`, values: [key] }).catch((error: unknown) => { throw explained(error) })
      const who = Entered.parse(entered.rows[0])
      this.#remember(key, who)
      return run(transaction(client), who)
    }) } finally { done() }
  }
  atTheDoor<T>(run: (tx: Transaction) => Promise<T>): Promise<T> {
    return this.#within(this.#door, (client) => run(transaction(client)))
  }
  cleanUp(): Promise<void> { return this.#within(this.#work, async (client) => { await client.query('select door.clean_up()') }) }
  whoUses(days: number): Promise<readonly Use[]> {
    return this.#within(this.#work, async (client) => z.array(Use).parse((await client.query({ text: 'select * from door.who_uses($1)', values: [days] })).rows))
  }
  stoppedTyping(organisation: string, file: string, holds: readonly string[]): Promise<void> { return this.#within(this.#work, async (client) => { await client.query({ text: 'select door.stopped_typing($1, $2, $3)', values: [organisation, file, holds] }) }) }
  letGo(server: string): Promise<void> { return this.#within(this.#work, async (client) => { await client.query({ text: 'select door.let_go($1)', values: [server] }) }) }
  nextJob(kinds: readonly string[]): Promise<Taken | undefined> {
    return this.#within(this.#work, async (client) => {
      const [row] = (await client.query({ text: 'select * from door.next_job($1)', values: [kinds] })).rows
      return row === undefined ? undefined : Taken.parse(row)
    })
  }
  onWith<T>(job: Taken, run: (tx: Transaction) => Promise<T>): Promise<T> {
    return this.#within(this.#work, async (client) => {
      await client.query({ text: 'select door.go_on($1, $2, $3)', values: [job.organisation_id, job.id, job.claim] }).catch((error: unknown) => { throw explained(error) })
      return run(transaction(client))
    })
  }
  finish(job: Taken): Promise<void> {
    return this.#within(this.#work, async (client) => { await client.query({ text: 'select door.finish_job($1, $2, $3)', values: [job.organisation_id, job.id, job.claim] }) })
  }
  async close(): Promise<void> {
    this.#closed = true
    await Promise.all([this.#app.end(), this.#door.end(), this.#work.end()])
  }

  #remember(key: string, { organisation_id: organisation, person_id: person, requests }: Entered): void {
    this.#holders.delete(key)
    this.#holders.set(key, { organisation, person, requests: requests ?? undefined })
    for (const oldest of this.#holders.keys()) { if (this.#holders.size <= mostHolders) break; this.#holders.delete(oldest) }
  }
  async #within<T>(pool: Pool, run: (client: PoolClient) => Promise<T>): Promise<T> {
    const client = await pool.connect().catch((error: unknown) => { throw new NotConnected('The database gave no connection, so nothing was begun', { cause: error }) }), report = this.#report
    let broken = false, ending = false
    try {
      await client.query('begin')
      const result = await run(client)
      if (this.#outside !== undefined && this.#taking.has(client)) await writeOutside(client, this.#outside)
      ending = true
      await client.query('commit')
      return result
    } catch (error) {
      if (ending) { broken = true; throw new CommitUnknown('The database did not say whether it saved this', { cause: error }) }
      await client.query('rollback').catch((second: unknown) => { broken = true; report(second) })
      throw error
    } finally {
      this.#taking.delete(client)
      client.release(broken)
    }
  }
}
