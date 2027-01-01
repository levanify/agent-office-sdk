import { giving, isRefusal, type ActionName, type Refusal } from '@office/core'
import { Schema } from 'effect'
import { realOffice, type RealOffice } from '../access/office-with-real-files.ts'
import { overMcp } from './over-mcp.ts'
import { agentOf, company, good, idIn, numberIn, type Caller, type Company } from './test-office.ts'
import type { Reply } from '@office/server'

type Fields = Readonly<Record<string, unknown>>
const reading: ReadonlySet<ActionName> = new Set<ActionName>(['search', 'fetch', 'download', 'open'])
export class WorkingAgent {
  readonly #who: Caller
  readonly #at = new Map<string, number>()
  readonly #said = { request: '', seen: '', characters: 0, calls: 0, refusals: 0 }
  constructor(who: Caller) {
    this.#who = who
  }
  get said(): {
    readonly request: string
    readonly seen: string
    readonly characters: number
    readonly calls: number
    readonly refusals: number
  } {
    return this.#said
  }
  knows(id: string, revision: number): void {
    this.#at.set(id, revision)
  }
  async tries(name: ActionName, input: Fields): Promise<Reply | Refusal> {
    const { request, seen } = this.#said,
      reply = await this.#who.send(name, {
        ...(request === '' ? {} : { request, seen: [seen] }),
        ...(reading.has(name) ? {} : { changeId: this.#who.changeId() }),
        ...input,
      })
    this.#said.calls++
    this.#said.characters += JSON.stringify(reply, (key, value: unknown) =>
      key === 'picture' ? undefined : value,
    ).length
    if (isRefusal(reply)) {
      this.#said.refusals++
      return reply
    }
    this.#said.request = idIn(reply, 'request')
    this.#said.seen = idIn(reply, 'seen')
    const id = typeof reply['id'] === 'string' ? reply['id'] : input['id']
    if (typeof id === 'string' && typeof reply['revision'] === 'number' && input['draft'] === undefined)
      this.#at.set(id, reply['revision'])
    return reply
  }
  async does(name: ActionName, input: Fields): Promise<Reply> {
    return good(await this.tries(name, input))
  }
  async makes(
    type: 'spreadsheet' | 'deck' | 'document',
    title: string,
    edits: readonly Fields[],
    more: Fields = {},
  ): Promise<string> {
    const id = idIn(await this.does('create', { type, title, ...more }))
    if (edits.length > 0) await this.edits(id, edits)
    return id
  }
  reads(id: string, place?: string, more: Fields = {}): Promise<Reply> {
    return this.does('fetch', { id, what: 'content', ...(place === undefined ? {} : { place }), ...more })
  }
  triesEdits(id: string, edits: readonly Fields[], more: Fields = {}): Promise<Reply | Refusal> {
    return this.tries('edit', { id, baseRevision: this.#at.get(id) ?? 0, edits, ...more })
  }
  async edits(id: string, edits: readonly Fields[], more: Fields = {}): Promise<Reply> {
    return good(await this.triesEdits(id, edits, more))
  }
  async bytesOf(reply: Reply): Promise<Uint8Array> {
    return new Uint8Array(await (await fetch(idIn(reply, 'url'))).arrayBuffer())
  }
}
export interface AgentsOffice {
  readonly its: RealOffice
  readonly acme: Company
  readonly agentFor: (person: Caller) => Promise<WorkingAgent>
  readonly close: () => Promise<void>
}
export async function agentsOffice(): Promise<AgentsOffice> {
  const its = await realOffice(),
    acme = await company(its.office, 'acme')
  return {
    its,
    acme,
    agentFor: async (person) => new WorkingAgent(overMcp(await agentOf(person), its.origin)),
    close: () => its.close(),
  }
}
export const Changed = giving({
  place: Schema.String,
  was: Schema.optional(Schema.String),
  text: Schema.optional(Schema.String),
  now: Schema.optional(
    giving({ value: Schema.Unknown, shown: Schema.optional(Schema.String), formula: Schema.optional(Schema.String) }),
  ),
})
export const revisionOf = (reply: Reply): number => numberIn(reply)

export const model: readonly Fields[] = [
  {
    edit: 'setCells',
    at: 'Sheet1!A1',
    values: [
      ['Norrland, SEK million', null, null],
      ['Item', '2026', 'Remark'],
      ['Revenue', 300, 'From the brief'],
      ['Margin', 0.2, 'From the brief'],
      ['Net debt', 142, 'From the brief'],
      ['Profit', '=B3*B4', null],
      ['Value', '=B6*8-B5', null],
      ['Shares, million', 24.6, null],
      ['Value per share', '=B7/B8', null],
    ],
  },
  { edit: 'setStyle', range: 'Sheet1!B4', numberFormat: '0.0%' },
  { edit: 'setStyle', range: 'Sheet1!B5:B9', numberFormat: '0.00' },
]
export const slide = (file: string): readonly Fields[] => [
  { edit: 'addSlide', layout: 'Title Only', where: 'end', title: 'Value is VAL per share, net debt DEBT' },
  { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'VAL' }, artifact: file, address: 'Sheet1!B9' },
  { edit: 'linkTo', at: 'Slide 1/Title 1', part: { find: 'DEBT' }, artifact: file, address: 'Sheet1!B5' },
]
