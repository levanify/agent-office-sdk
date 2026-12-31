import { Result, Schema } from 'effect'
import {
  giving,
  turnedInto,
  readAs,
  createReply,
  decideAction,
  deleteAction,
  downloadReply,
  editAction,
  fetchReply,
  mergeAction,
  openAction,
  refuse,
  restoreAction,
  searchAction,
  sessionAction,
  shareAction,
  undoAction,
  uploadAction,
  type ActionName,
  type actions,
} from '@office/core'
import { Lifetime } from '@office/draw/editor'
import type { Answered, Asked, Door } from './door.ts'
import { Failure, failureFrom, isUnreached, unreadable } from './failure.ts'
import { Described, fitted } from './older-server.ts'

type Definition<Name extends ActionName> = (typeof actions)[Name]
export type InputOf<Name extends ActionName> = Omit<Definition<Name>['input']['Encoded'], 'changeId'> & {
  readonly changeId?: string
}
type Replies = { readonly [Name in ActionName]: Definition<Name>['reply']['Type'] }
export type ReplyOf<Name extends ActionName> = Replies[Name]
const replies: Readonly<{ readonly [Name in ActionName]: Schema.Codec<Replies[Name], unknown> }> = {
  search: searchAction.reply,
  fetch: fetchReply,
  download: downloadReply,
  open: openAction.reply,
  upload: uploadAction.reply,
  create: createReply,
  edit: editAction.reply,
  undo: undoAction.reply,
  restore: restoreAction.reply,
  merge: mergeAction.reply,
  share: shareAction.reply,
  delete: deleteAction.reply,
  decide: decideAction.reply,
  session: sessionAction.reply,
}
const onlyReads: Readonly<{ readonly [Name in ActionName]: Definition<Name>['kind'] extends 'reads' ? true : false }> =
  {
    search: true,
    fetch: true,
    download: true,
    open: true,
    upload: false,
    create: false,
    edit: false,
    undo: false,
    restore: false,
    merge: false,
    share: false,
    delete: false,
    decide: false,
    session: false,
  }

const Refused = giving({
  refused: Schema.optional(Schema.String),
  reason: Schema.optional(Schema.String),
  code: Schema.optional(Schema.String),
  message: Schema.optional(Schema.String),
})
const Wrong = Schema.Union([turnedInto(giving({ error: Refused }), (x) => x.error), Refused])
const pauses: readonly number[] = [400, 1_200, 3_000]
const mayBeOlder: readonly string[] = ['invalid', 'not_found', 'unsupported']
const letters = '0123456789abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ'
const worthAnotherTry: readonly number[] = [502, 503, 504]
const reasonOf = (status: number): string =>
  status === 401
    ? 'signed_out'
    : status === 403 || status === 404
      ? 'not_allowed'
      : status === 503
        ? 'maintenance'
        : status === 504
          ? 'no_answer'
          : status >= 500
            ? 'server'
            : 'invalid'
const messageOf = (status: number): string =>
  status === 401
    ? 'Sign in again to go on'
    : status === 403 || status === 404
      ? 'You have no access to this, or it does not exist'
      : status === 503
        ? 'The server is being looked after. Try again in a moment'
        : status >= 500
          ? 'The server had a problem with this. Nothing was changed that you were not told about'
          : 'The server refused this'

export function readJson(text: string): unknown {
  try {
    return Schema.decodeUnknownSync(Schema.Unknown)(JSON.parse(text))
  } catch {
    return refuse('invalid', 'This is not JSON')
  }
}

export function freshId(length = 20): string {
  return [...crypto.getRandomValues(new Uint8Array(length))].map((n) => letters[n % letters.length]).join('')
}

export class Calls {
  readonly #door: Door
  readonly #life: Lifetime
  readonly #signedOut: (why: string | undefined) => void
  #generation: string | undefined
  #identity = new Lifetime()
  #server: Promise<Described | undefined> | undefined
  constructor(door: Door, life: Lifetime, signedOut: (why: string | undefined) => void) {
    this.#door = door
    this.#life = life
    life.until(() => {
      this.#identity.close()
    })
    this.#signedOut = signedOut
  }
  get generation(): string | undefined {
    return this.#generation
  }
  heardGeneration(generation: string): void {
    this.#generation = generation
  }
  forgetPerson(): void {
    this.#identity.close()
    this.#identity = new Lifetime()
    this.#server = undefined
  }
  readonly freshChangeId = (): string => `${this.#generation ?? 'g1'}-${freshId()}`

  async act<Name extends ActionName>(name: Name, input: InputOf<Name>, connection?: string): Promise<ReplyOf<Name>> {
    const writes = !onlyReads[name]
    const asked = writes && input.changeId === undefined ? { ...input, changeId: this.freshChangeId() } : input
    return this.read<ReplyOf<Name>>(await this.#fitting(name, asked, connection), replies[name])
  }
  readonly ask = async <Reply>(
    action: string,
    input: Readonly<Record<string, unknown>>,
    reply: Schema.Codec<Reply, unknown>,
    connection?: string,
  ): Promise<Reply> => {
    if (!(action in replies)) throw new Failure({ reason: 'invalid', message: `There is no action called ${action}` })
    return this.read(await this.#fitting(action, input, connection), reply)
  }
  #ended(): Failure {
    return this.#life.open
      ? new Failure({ reason: 'someone_else', message: 'Somebody else signed in on this page meanwhile' })
      : new Failure({ reason: 'closed', message: 'This client has closed' })
  }
  #still(identity: Lifetime): void {
    if (!this.#life.open || !identity.open) throw this.#ended()
  }
  static callerOf(calls: Calls) {
    const identity = calls.#identity,
      check = () => {
        calls.#still(identity)
      }
    const wait = async <T>(start: () => Promise<T>): Promise<T> => {
      check()
      const ended = Promise.withResolvers<never>()
      const release = identity.until(() => {
        if (!identity.open) ended.reject(calls.#ended())
      })
      try {
        const result = await Promise.race([start(), ended.promise])
        check()
        return result
      } finally {
        release()
      }
    }
    return { check, wait }
  }
  async send(asked: Asked): Promise<Answered> {
    const identity = this.#identity,
      { check, wait } = Calls.callerOf(this)
    const answer = await this.#tried(() => wait(() => this.#door.ask(asked)), identity)
    check()
    return this.#checked(
      { ...answer, text: () => wait(() => answer.text()), bytes: () => wait(() => answer.bytes()) },
      identity,
    )
  }
  async #tried(ask: () => Promise<Answered>, identity: Lifetime): Promise<Answered> {
    for (const pause of pauses) {
      const answer = await ask().catch((error: unknown) => {
        const failure = failureFrom(error)
        if (!isUnreached(failure)) throw failure
        return undefined
      })
      if (answer !== undefined && !worthAnotherTry.includes(answer.status)) return answer
      await new Promise<void>((go) => {
        identity.after(pause, identity.until(go))
      })
    }
    return ask()
  }
  async read<Reply>(answer: Answered, schema: Schema.Codec<Reply, unknown>): Promise<Reply> {
    const reply = readAs(schema, readJson(await answer.text()))
    if (Result.isFailure(reply)) throw unreadable()
    return reply.success
  }

  async #fitting(action: string, input: object, connection: string | undefined): Promise<Answered> {
    const identity = this.#identity,
      asked: Readonly<Record<string, unknown>> = { ...input },
      ask = (body: object): Promise<Answered> =>
        this.send({ method: 'POST', path: `/v1/${action}`, body: JSON.stringify(body), connection })
    try {
      return await ask(asked)
    } catch (error) {
      if (!(error instanceof Failure) || !mayBeOlder.includes(error.reason)) throw error
      this.#still(identity)
      const server = await (this.#server ??= this.#described(identity))
      this.#still(identity)
      const fits = server === undefined ? undefined : fitted(server, action, asked)
      if (fits === undefined) throw error
      return ask(fits)
    }
  }
  async #described(identity: Lifetime): Promise<Described | undefined> {
    try {
      return await this.read(await this.send({ method: 'GET', path: '/v1/description' }), Described)
    } catch (error) {
      if (!(error instanceof Failure)) throw error
      if (identity === this.#identity) this.#server = undefined
      return undefined
    }
  }
  async #checked(answer: Answered, identity: Lifetime): Promise<Answered> {
    if (answer.status >= 200 && answer.status < 300) return answer
    const text = await answer.text()
    this.#still(identity)
    const said = readAs(Wrong, readJson(text))
    const reason =
      Result.getOrUndefined(said)?.reason ??
      Result.getOrUndefined(said)?.refused ??
      Result.getOrUndefined(said)?.code ??
      reasonOf(answer.status)
    if (answer.status === 401) this.#signedOut(reason === 'closed' ? Result.getOrUndefined(said)?.message : undefined)
    throw new Failure({
      reason: reason === 'no_session' || reason === 'closed' ? 'signed_out' : reason,
      message: Result.getOrUndefined(said)?.message ?? messageOf(answer.status),
    })
  }
}
