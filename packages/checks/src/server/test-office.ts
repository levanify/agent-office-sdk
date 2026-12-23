import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { isRefusal, type ActionName, type Refusal } from '@office/core'
import { expect } from 'vitest'
import { z } from 'zod'
import {
  createServer,
  scratchDatabase,
  startLocalDatabase,
  toolsInContainer,
  type Office,
  type PostgresTools,
  type Reply,
  type ScratchDatabase,
  type ServerOptions,
} from '@office/server'
import { notes } from './notes-served.ts'

export interface Place {
  readonly database: ScratchDatabase
  readonly folder: string
  readonly drop: () => Promise<void>
}
export async function testDatabase(): Promise<{ readonly owner: string; readonly password: string }> {
  const owner = process.env['OFFICE_TEST_DATABASE']
  return owner === undefined ? startLocalDatabase() : { owner, password: decodeURIComponent(new URL(owner).password) }
}
export const toolsOfTests = (): PostgresTools => toolsInContainer(process.env['OFFICE_TEST_CONTAINER'])
export async function makePlace(): Promise<Place> {
  const { owner, password } = await testDatabase(),
    database = await scratchDatabase(owner, password, () => undefined),
    folder = await mkdtemp(join(tmpdir(), 'office-'))
  return {
    database,
    folder,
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
export const openOffice = (place: Place, wishes: Partial<ServerOptions> = {}): Office =>
  createServer({
    database: { owner: place.database.owner, password: place.database.password },
    files: place.folder,
    origin: 'http://localhost:4100',
    types: [notes],
    report: (error) => {
      process.stderr.write(`${toldOf(error)}\n`)
    },
    ...wishes,
  })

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
export const listIn = <T>(reply: Reply, field: string, one: z.ZodType<T>): readonly T[] =>
  z.array(one).parse(reply[field] ?? [])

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
  on(office: Office): Caller {
    return new Caller(office, this.key)
  }
  changeId(): string {
    return `${this.#generation}-${this.key.slice(-8)}-${this.#turns.next++}-${Math.random().toString(36).slice(2)}`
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
        [...lines]
          .reverse()
          .map((l) => ({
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
async function begin(office: Office, arrival: string, organisation: string): Promise<string> {
  return good(await office.signIn.start(arrival, good(await office.signIn.choose(arrival, organisation)).print)).key
}
const arriving = (office: Office, name: string, where: string) =>
  office.signIn.arrive({
    issuer: 'https://test',
    subject: `${name}@${where}`,
    email: `${name}@${where}.test`,
    emailChecked: true,
    name,
  })

export interface Company {
  readonly id: string
  readonly boss: Caller
  readonly shared: string
}
export async function company(office: Office, name: string): Promise<Company> {
  const { arrival } = await arriving(office, 'boss', name),
    id = await office.signIn.foundOrganisation(arrival, name)
  if (typeof id !== 'string') throw new Error(id.message)
  const boss = new Caller(office, await begin(office, arrival, id))
  return { id, boss, shared: good(await office.settings.addWorkspace(boss.key, 'Shared', 'UTC')).id }
}
export async function joins(office: Office, to: Company, name: string, role?: string): Promise<Caller> {
  const invited = good(await office.settings.invite(to.boss.key, `${name}@${to.id.toLowerCase()}.test`, false)),
    { arrival } = await arriving(office, name, to.id.toLowerCase()),
    accepted = await office.signIn.acceptInvite(arrival, invited.key)
  if (typeof accepted !== 'string') throw new Error(accepted.message)
  const caller = new Caller(office, await begin(office, arrival, to.id))
  if (role !== undefined)
    good(
      await to.boss.approve(
        await to.boss.send('share', {
          id: to.shared,
          change: { kind: 'give', to: `${name}@${to.id.toLowerCase()}.test`, role },
          changeId: to.boss.changeId(),
        }),
      ),
    )
  return caller
}
export async function comesBack(
  office: Office,
  to: Company,
  name: string,
  where = to.id.toLowerCase(),
): Promise<Caller | undefined> {
  const { arrival, organisations } = await arriving(office, name, where)
  if (!organisations.some((o) => o.id === to.id)) return undefined
  const key = await begin(office, arrival, to.id)
  return new Caller(office, key, office.act, good(await office.settings.me(key)).generation)
}
export async function agentOf(caller: Caller, onlyReads = false): Promise<Caller> {
  const asked = good(
    await caller.office.signIn.askFor(caller.key, {
      app: 'claude',
      appName: 'Claude',
      kind: 'agent',
      onlyReads,
      resource: '',
      days: 30,
    }),
  )
  return new Caller(caller.office, good(await caller.office.signIn.start(asked.arrival, asked.says.print)).key)
}
export const emailOf = (to: Company, name: string): string =>
  name === 'boss' ? `boss@${name}.test` : `${name}@${to.id.toLowerCase()}.test`
