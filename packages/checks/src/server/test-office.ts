import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Principal } from '@agent-access/client'
import { pretendPeople, type Pretend } from '@agent-access/client/testing'
import { isRefusal, type ActionName, type Refusal } from '@office/core'
import { expect } from 'vitest'
import { Schema } from 'effect'
import {
  createServer,
  keyFrom,
  scratchDatabase,
  startLocalDatabase,
  startServer,
  toolsInContainer,
  type Office,
  type PostgresTools,
  type Reply,
  type ScratchDatabase,
  type ServerOptions,
  type Started,
  type StartOptions,
} from '@office/server'
import { notes } from './notes-served.ts'

export interface Place {
  readonly database: ScratchDatabase
  readonly folder: string
  readonly people: Pretend
  readonly drop: () => Promise<void>
}
export async function testDatabase(): Promise<{ readonly owner: string; readonly password: string }> {
  const owner = process.env['OFFICE_TEST_DATABASE']
  return owner === undefined ? startLocalDatabase() : { owner, password: decodeURIComponent(new URL(owner).password) }
}
export const toolsOfTests = (): PostgresTools => toolsInContainer(process.env['OFFICE_TEST_CONTAINER'])
export const usualOrigin = 'http://localhost:4100'
export const somePeople = (origin = usualOrigin): Pretend =>
  pretendPeople({ origin, resource: `${origin}/mcp`, scopes: ['read', 'write'] })
interface Known {
  readonly people: Pretend
  readonly origin: string
}
const known = new WeakMap<Office, Known>()
export function knows(office: Office, people: Pretend, origin = usualOrigin): Office {
  known.set(office, { people, origin })
  return office
}
function knownIn(office: Office): Known {
  const its = known.get(office)
  if (its === undefined) throw new Error('Say who the people of this server are, with knows()')
  return its
}
export const peopleOf = (office: Office): Pretend => knownIn(office).people
export const originOf = (office: Office): string => knownIn(office).origin
export async function makePlace(): Promise<Place> {
  const { owner, password } = await testDatabase(),
    database = await scratchDatabase(owner, password, () => undefined),
    folder = await mkdtemp(join(tmpdir(), 'office-'))
  return {
    database,
    folder,
    people: somePeople(),
    drop: async () => {
      await database.drop()
      await rm(folder, { recursive: true, force: true })
    },
  }
}
export const toldOf = (error: unknown): string =>
  error instanceof Error
    ? `${error.stack ?? error.message}\n${error.cause === undefined ? '' : toldOf(error.cause)}`
    : JSON.stringify(error)
export const openOffice = (place: Place, wishes: Partial<Omit<ServerOptions, 'people'>> = {}): Office =>
  knows(
    createServer({
      database: { owner: place.database.owner, password: place.database.password },
      files: place.folder,
      origin: usualOrigin,
      people: place.people,
      types: [notes],
      report: (error) => {
        process.stderr.write(`${toldOf(error)}\n`)
      },
      ...wishes,
    }),
    place.people,
    wishes.origin,
  )

export async function startAt(
  place: Place,
  options: Partial<Omit<StartOptions, 'people'>> & Pick<StartOptions, 'address' | 'port'>,
): Promise<Started> {
  const its = await startServer({
    database: { owner: place.database.owner, password: place.database.password },
    files: place.folder,
    host: '127.0.0.1',
    ...options,
    people: () => place.people,
  })
  knows(its.office, place.people, new URL(options.address).origin)
  return its
}

export function good<T extends object | true>(value: T | Refusal): T {
  if (isRefusal(value)) throw new Error(`${value.refused}: ${value.message}`)
  return value
}
export const idIn = (reply: Reply, field = 'id'): string => {
  const value = reply[field]
  if (typeof value !== 'string') throw new Error(`There is no ${field}`)
  return value
}
export const numberIn = (reply: Reply, field = 'revision'): number => {
  const value = reply[field]
  if (typeof value !== 'number') throw new Error(`There is no ${field}`)
  return value
}

export const saying = (part: string): unknown => expect.stringContaining(part)
export const matching = (form: RegExp): unknown => expect.stringMatching(form)
export const holding = (part: object): unknown => expect.arrayContaining([expect.objectContaining(part)])
export const anyText = (): unknown => expect.any(String)
export const listIn = <T>(reply: Reply, field: string, one: Schema.Codec<T, unknown>): readonly T[] =>
  Schema.decodeUnknownSync(Schema.Array(one))(reply[field] ?? [])

const Key = Schema.Struct({
  authorization: Schema.optional(Schema.String),
  cookie: Schema.optional(Schema.String),
  place: Schema.optional(Schema.String),
})
export function headersOf(key: string): Readonly<Record<string, string>> {
  const { authorization, cookie, place } = Schema.decodeUnknownSync(Key)(JSON.parse(key))
  return {
    ...(authorization === undefined ? {} : { authorization }),
    ...(cookie === undefined ? {} : { cookie }),
    ...(place === undefined ? {} : { 'x-office-organisation': place }),
  }
}
type Carrier = (key: string, name: ActionName, input: Readonly<Record<string, unknown>>) => Promise<Reply | Refusal>
export class Caller {
  readonly #carry: Carrier
  readonly office: Office
  readonly key: string
  readonly #generation: string
  readonly #turns = { next: 0 }
  constructor(office: Office, key: string, carry: Carrier = office.act, generation = 'g1') {
    this.office = office
    this.key = key
    this.#carry = carry
    this.#generation = generation
  }
  get shows(): Readonly<Record<string, string>> {
    const headers = headersOf(this.key)
    return 'cookie' in headers ? { ...headers, origin: knownIn(this.office).origin } : headers
  }
  cookies(url: string): { readonly name: string; readonly value: string; readonly url: string }[] {
    const { cookie = '', place = '' } = Schema.decodeUnknownSync(Key)(JSON.parse(this.key)),
      [name = '', value = ''] = cookie.split('=')
    return [
      { name, value, url },
      { name: 'office-in', value: place, url },
    ]
  }
  on(office: Office): Caller {
    return new Caller(office, this.key)
  }
  changeId(): string {
    return `${this.#generation}-${this.#turns.next++}-${Math.random().toString(36).slice(2)}`
  }
  send(name: ActionName, input: Readonly<Record<string, unknown>>): Promise<Reply | Refusal> {
    return this.#carry(this.key, name, input)
  }
  async do(name: ActionName, input: Readonly<Record<string, unknown>>): Promise<Reply> {
    return good(
      await this.send(
        name,
        ['search', 'fetch', 'download', 'open'].includes(name) ? input : { changeId: this.changeId(), ...input },
      ),
    )
  }
  async read(id: string, more: Readonly<Record<string, unknown>> = {}): Promise<Reply> {
    return this.do('fetch', { id, what: 'content', ...more })
  }
  async lines(id: string, more: Readonly<Record<string, unknown>> = {}): Promise<readonly string[]> {
    return textsIn(await this.read(id, more))
  }
  async note(title: string, lines: readonly (string | number)[], into?: string): Promise<string> {
    const id = idIn(await this.do('create', { type: 'document', title, ...(into === undefined ? {} : { in: into }) }))
    if (lines.length > 0)
      await this.edit(
        id,
        [...lines].reverse().map((l) => ({
          edit: 'insertLine',
          after: 'start',
          line: typeof l === 'number' ? { number: l } : { text: l },
        })),
      )
    return id
  }
  async edit(
    id: string,
    edits: readonly Readonly<Record<string, unknown>>[],
    more: Readonly<Record<string, unknown>> = {},
  ): Promise<Reply> {
    return good(await this.tryEdit(id, edits, more))
  }
  async tryEdit(
    id: string,
    edits: readonly Readonly<Record<string, unknown>>[],
    more: Readonly<Record<string, unknown>> = {},
  ): Promise<Reply | Refusal> {
    const look = await this.send('fetch', { id, what: 'outline' })
    return isRefusal(look)
      ? look
      : this.send('edit', {
          id,
          changeId: this.changeId(),
          request: idIn(look, 'request'),
          seen: [idIn(look, 'seen')],
          baseRevision: numberIn(look),
          edits,
          ...more,
        })
  }
  async approve(reply: Reply | Refusal): Promise<Reply | Refusal> {
    const url = idIn(good(reply), 'approvalUrl'),
      id = url.split('/').at(-1) ?? ''
    return this.send('decide', { id, decisions: [{ item: id, choice: 'approve' }], changeId: this.changeId() })
  }
}
export function textsIn(reply: Reply): readonly string[] {
  const { text } = reply
  return Array.isArray(text)
    ? text.map((t: unknown) => (typeof t === 'object' && t !== null && 'text' in t ? String(t.text) : ''))
    : []
}
class PeopleIn {
  readonly #ids = new Map<string, string>()
  with(name: string, id: string): this {
    this.#ids.set(name, id)
    return this
  }
  called(name: string): string {
    const id = this.#ids.get(name)
    if (id === undefined) throw new Error(`Nobody in this company is called ${name}`)
    return id
  }
}
export interface Company {
  readonly id: string
  readonly boss: Caller
  readonly shared: string
  readonly people: PeopleIn
}
export function comesIn(office: Office, person: string, place: string): Caller {
  return new Caller(office, keyFrom({ cookie: peopleOf(office).signIn(person), place }))
}
export function founded(
  people: Pretend,
  name: string,
): { readonly id: string; readonly person: string; readonly cookie: string } {
  const id = people.organization(name),
    { id: person, cookie } = people.person('boss')
  people.join(person, id, 'admin')
  return { id, person, cookie }
}
export async function company(office: Office, name: string): Promise<Company> {
  const { id, person, cookie } = founded(peopleOf(office), name),
    boss = new Caller(office, keyFrom({ cookie, place: id }))
  return {
    id,
    boss,
    shared: good(await office.settings.addWorkspace(boss.key, 'Shared', 'UTC')).id,
    people: new PeopleIn().with('boss', person),
  }
}
export async function joins(office: Office, to: Company, name: string, role?: string): Promise<Caller> {
  const { id } = peopleOf(office).person(name, to.id)
  to.people.with(name, id)
  if (role !== undefined) {
    const boss = to.boss.on(office),
      change = { kind: 'give', to: whomOf(to, name), role }
    good(await boss.approve(await boss.send('share', { id: to.shared, change, changeId: boss.changeId() })))
  }
  return comesIn(office, id, to.id)
}
export function personIn(to: Company, name: string): string {
  return to.people.called(name)
}
export const whomOf = (to: Company, name: string): Principal => `member:${to.id}:${personIn(to, name)}`
export async function principalOf(who: Caller): Promise<Principal> {
  const { person, organisation } = good(await who.office.settings.me(who.key))
  return `member:${organisation.id}:${person.id}`
}
export async function isRemoved(boss: Caller, who: Caller): Promise<void> {
  const { office } = boss,
    { person, organisation } = good(await office.settings.me(who.key))
  peopleOf(office).leave(person.id, organisation.id)
  good(await office.settings.people(boss.key))
}
export const holderOf = (office: Office, token: string): Caller =>
  new Caller(office, keyFrom({ authorization: `Bearer ${token}` }))
export const tokenOf = ({ shows }: Caller): string => (shows['authorization'] ?? '').replace('Bearer ', '')
export const everybodyIn = (to: Company): Principal => `organization:${to.id}`
export async function comesBack(office: Office, to: Company, name: string): Promise<Caller | undefined> {
  const id = personIn(to, name),
    now = await peopleOf(office).identity(id)
  if (now?.organizations.some((one) => one.id === to.id) !== true) return undefined
  const { key } = comesIn(office, id, to.id)
  return new Caller(office, key, office.act, good(await office.settings.me(key)).generation)
}
export async function agentOf(caller: Caller, onlyReads = false, name = 'Claude'): Promise<Caller> {
  const { office, key } = caller,
    { person, organisation } = good(await office.settings.me(key)),
    token = peopleOf(office).allow(person.id, {
      name,
      organization: organisation.id,
      scopes: onlyReads ? ['read'] : ['read', 'write'],
    })
  return holderOf(office, token)
}
export async function leaves(office: Office, to: Company, name: string): Promise<void> {
  peopleOf(office).leave(personIn(to, name), to.id)
  good(await office.settings.people(to.boss.key))
}
