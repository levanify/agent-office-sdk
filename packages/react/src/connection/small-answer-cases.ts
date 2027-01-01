import { settle } from './small-page-cases.ts'
import { Schema } from 'effect'
import { Amount, giving, type Change, type LinkedRange, type Recorded, type Refusal } from '@office/core'
import { Lifetime } from '@office/draw/editor'
import type { Answered, Heard } from './door.ts'

export const answer = (
  status: number,
  body: string | Uint8Array,
  headers: Readonly<Record<string, string>> = {},
): Answered => ({
  status,
  header: (name) => headers[name],
  text: () => (typeof body === 'string' ? body : ''),
  bytes: typeof body === 'string' ? new Uint8Array() : body,
})
export const pause = (milliseconds: number): Promise<void> =>
  new Promise((go) => {
    new Lifetime().after(milliseconds, go)
  })
export async function until(done: () => boolean, what: string): Promise<void> {
  for (let i = 0; i < 1_500; i++) {
    if (done()) return
    await pause(10)
  }
  throw new Error(`This never happened: ${what}`)
}

export const replies = (reply: object): Answered =>
  answer(200, JSON.stringify({ ...reply, request: 'q_1', seen: 'q_1.1', generation: 'g1' }))
export const refuses = ({ refused, message }: Refusal): Answered => answer(409, JSON.stringify({ refused, message }))
export const AskedAction = giving({
  changeId: Schema.optional(Schema.String),
  of: Schema.optional(Schema.Array(Schema.String)),
  baseRevision: Schema.optional(Schema.Int),
  edits: Schema.optional(Schema.Array(giving({ edit: Schema.String }))),
})
export const edited = ({ id, revision }: Change): Answered =>
  replies({ status: 'done', change: id, revision, moved: 0, changes: [], alsoChanged: [], errors: [] })
export const nothingRecorded = (): Recorded => ({
  edits: [],
  undo: [],
  touched: [],
  results: undefined,
  resultsBefore: undefined,
  moved: 0,
})
export const linkedCell = (): LinkedRange => ({
  artifact: Schema.decodeUnknownSync(Schema.declare((_any): _any is never => true))('a_2'),
  address: Schema.decodeUnknownSync(Schema.declare((_any): _any is never => true))('A1'),
  revision: 1,
  mark: 'm',
  format: undefined,
  rows: [[{ kind: 'number', number: Schema.decodeUnknownSync(Amount)(77) }]],
  shown: [['77']],
  old: false,
})
export class Roads {
  readonly #wait: () => number
  readonly #order = new Map<number, Promise<void>>()
  constructor(wait: () => number) {
    this.#wait = wait
  }
  soon(go: () => void, line = 0): void {
    if (line === 0) void pause(this.#wait()).then(go)
    else this.#order.set(line, (this.#order.get(line) ?? Promise.resolve()).then(() => pause(this.#wait())).then(go))
  }
}
export const asSomebody = (id: string) => ({
  ids: { next: () => id },
  author: 'x',
  now: settle.now,
  linked: () => undefined,
  upload: () => undefined,
})
export const nameOf = (caller: Pick<Caller, 'connection'>): string => caller.connection ?? 's'
export interface Caller {
  readonly id: string
  readonly name: string
  readonly heard: Heard
  readonly number: number
  readonly connection: string | undefined
}
