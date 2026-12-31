import { Effect, Schema } from 'effect'
import type { ActionName } from '@office/core'
import type { Calls, InputOf, ReplyOf } from './calls.ts'
import type { Answered, Asked, Door } from './door.ts'
import { unreadable } from './failure.ts'
import { promised, type Work } from './page-runner.ts'
import { asPromise } from './published-lists.ts'
import type { PersonPages } from './person-pages.ts'
import type { Wire } from './wire.ts'

type PublishedAsked = Omit<Asked, 'onlyReads'>
export interface PublishedAnswer extends Pick<Answered, 'status' | 'header'> {
  readonly text: () => Promise<string>
  readonly bytes: () => Promise<Uint8Array>
}
interface Parsing<T> {
  readonly safeParse: (
    value: unknown,
  ) => { readonly success: true; readonly data: T } | { readonly success: false; readonly data?: undefined }
}
export interface PublishedCalls {
  readonly generation: string | undefined
  readonly heardGeneration: (generation: string) => void
  readonly forgetPerson: () => void
  readonly freshChangeId: () => string
  readonly act: <Name extends ActionName>(
    name: Name,
    input: InputOf<Name>,
    connection?: string,
  ) => Promise<ReplyOf<Name>>
  readonly ask: <Reply>(
    action: string,
    input: Readonly<Record<string, unknown>>,
    reply: Parsing<Reply>,
    connection?: string,
  ) => Promise<Reply>
  readonly send: (asked: PublishedAsked) => Promise<PublishedAnswer>
  readonly read: <Reply>(answer: PublishedAnswer, schema: Parsing<Reply>) => Promise<Reply>
}
type Still = <T>(work: Work<T>) => Work<T>
const answer = ({ status, header, text, bytes }: Answered, still: Still = (work) => work): PublishedAnswer => ({
  status,
  header,
  text: () => promised(still(Effect.sync(text))),
  bytes: () => promised(still(Effect.succeed(bytes))),
})
const parsed = <T>(schema: Parsing<T>, value: unknown): Work<T> =>
  Effect.suspend(() => {
    const reply = schema.safeParse(value)
    return reply.success ? Effect.succeed(reply.data) : Effect.fail(unreadable())
  })

export const publishedCalls = (calls: Calls, json: (text: string) => unknown): PublishedCalls => ({
  get generation() {
    return calls.generation
  },
  heardGeneration: (generation) => {
    calls.heardGeneration(generation)
  },
  forgetPerson: () => {
    calls.forgetPerson()
  },
  freshChangeId: calls.freshChangeId,
  act: (name, input, connection) => promised(calls.act(name, input, connection)),
  ask: (action, input, reply, connection) =>
    promised(Effect.flatMap(calls.ask(action, input, Schema.Unknown, connection), (value) => parsed(reply, value))),
  send: (asked) => {
    const still = calls.caller()
    return promised(Effect.map(calls.send(asked), (its) => answer(its, still)))
  },
  read: async (its, schema) => promised(parsed(schema, json(await its.text()))),
})

const publishedDoor = (door: Door) => ({
  ask: (asked: PublishedAsked): Promise<PublishedAnswer> => promised(Effect.map(door.ask(asked), (its) => answer(its))),
  dial: door.dial,
  whenBack: door.whenBack,
})
export const publishedWire = (wire: Wire, calls: PublishedCalls) => ({
  door: publishedDoor(wire.door),
  calls,
  ticket: asPromise(() => wire.ticket),
  snapshot: asPromise(wire.snapshot),
  source: asPromise(wire.source),
  edits: asPromise(wire.edits),
  font: asPromise(wire.font),
  sendFile: asPromise(wire.sendFile),
})
export const publishedPages = (pages: PersonPages) => ({
  me: asPromise(() => pages.me),
  ticket: asPromise(() => pages.ticket),
  places: asPromise(() => pages.places),
  holds: asPromise(pages.holds),
  workIn: asPromise(pages.workIn),
  signOut: asPromise(() => pages.signOut),
  planAndUse: asPromise(() => pages.planAndUse),
  people: asPromise(() => pages.people),
  makeWorkspace: asPromise(pages.makeWorkspace),
  access: asPromise(pages.access),
  connecting: asPromise(() => pages.connecting),
  ownerless: asPromise(() => pages.ownerless),
  giveOwner: asPromise(pages.giveOwner),
  approval: asPromise(pages.approval),
})
