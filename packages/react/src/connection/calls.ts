import { Deferred, Effect, Result, Schedule, Schema } from 'effect'
import {
  giving,
  turnedInto,
  readAs,
  createReply,
  decideAction,
  deleteAction,
  editAction,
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
import { onceUntilItFails, startedInto } from '@office/draw/editor/effect'
import type { Answered, Asked, Door } from './door.ts'
import { Failure, isUnreached, offline, unreadable } from './failure.ts'
import { Described, fitted } from './older-server.ts'
import { type Work } from './page-runner.ts'

type Definition<Name extends ActionName> = (typeof actions)[Name]
export type InputOf<Name extends ActionName> = Omit<Definition<Name>['input']['Encoded'], 'changeId'> & {
  readonly changeId?: string
}
type Replies = { readonly [Name in ActionName]: Definition<Name>['reply']['Type'] }
export type ReplyOf<Name extends ActionName> = Replies[Name]
const Basis = giving({ request: Schema.String, seen: Schema.String, revision: Schema.Int })
type ContentReplies = typeof import('./content-replies.ts')
type Arriving = { readonly [Name in ActionName]: Work<Schema.Codec<Replies[Name], unknown>> }
const repliesWith = (content: Work<ContentReplies>): Arriving => ({
  search: Effect.succeed(searchAction.reply),
  fetch: Effect.map(content, ({ fetchReply }) => fetchReply),
  download: Effect.map(content, ({ downloadReply }) => downloadReply),
  open: Effect.succeed(openAction.reply),
  upload: Effect.succeed(uploadAction.reply),
  create: Effect.succeed(createReply),
  edit: Effect.succeed(editAction.reply),
  undo: Effect.succeed(undoAction.reply),
  restore: Effect.succeed(restoreAction.reply),
  merge: Effect.succeed(mergeAction.reply),
  share: Effect.succeed(shareAction.reply),
  delete: Effect.succeed(deleteAction.reply),
  decide: Effect.succeed(decideAction.reply),
  session: Effect.succeed(sessionAction.reply),
})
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
const reading: ReadonlySet<string> = new Set(
  Object.entries(onlyReads).flatMap(([name, isReading]) => (isReading ? [name] : [])),
)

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

const closed = (): Failure => new Failure({ reason: 'closed', message: 'This client has closed' })
const someoneElse = (): Failure =>
  new Failure({ reason: 'someone_else', message: 'Somebody else signed in on this page meanwhile' })

class NotNow {
  readonly _tag = 'NotNow'
  readonly answer: Answered
  constructor(answer: Answered) {
    this.answer = answer
  }
}
const mayGoLater = () =>
  Schedule.recurs(pauses.length).pipe(Schedule.modifyDelay(({ output }) => Effect.succeed(pauses[output] ?? 0)))
const goesOnAlone = <T>(work: Work<T>): Work<T> =>
  Effect.suspend(() => startedInto(Deferred.makeUnsafe<T, Failure>(), work))
const patiently = (ask: Work<Answered>): Work<Answered> =>
  ask.pipe(
    Effect.flatMap((answer) =>
      worthAnotherTry.includes(answer.status) ? Effect.fail(new NotNow(answer)) : Effect.succeed(answer),
    ),
    Effect.retry({ schedule: mayGoLater(), while: (error) => error instanceof NotNow || isUnreached(error) }),
    Effect.catchTag('NotNow', ({ answer }) => Effect.succeed(answer)),
  )

export type AsCaller = <T>(work: Work<T>) => Work<T>
export class Calls {
  readonly #door: Door
  readonly #life: Lifetime
  readonly #signedOut: (why: string | undefined) => void
  #generation: string | undefined
  #caller = Deferred.makeUnsafe<never, Failure>()
  #server: Work<Described>
  readonly #replies: Arriving
  constructor(
    door: Door,
    life: Lifetime,
    signedOut: (why: string | undefined) => void,
    content: () => Promise<ContentReplies> = () => import('./content-replies.ts'),
  ) {
    this.#replies = repliesWith(onceUntilItFails(Effect.tryPromise({ try: content, catch: () => offline() })))
    this.#door = door
    this.#life = life
    life.until(() => {
      Deferred.doneUnsafe(this.#caller, Effect.fail(closed()))
    })
    this.#signedOut = signedOut
    this.#server = this.#describes()
  }
  get generation(): string | undefined {
    return this.#generation
  }
  heardGeneration(generation: string): void {
    this.#generation = generation
  }
  forgetPerson(): void {
    const before = this.#caller
    this.#caller = Deferred.makeUnsafe<never, Failure>()
    this.#server = this.#describes()
    Deferred.doneUnsafe(before, Effect.fail(someoneElse()))
  }
  readonly freshChangeId = (): string => `${this.#generation ?? 'g1'}-${freshId()}`
  readonly caller = (): AsCaller => {
    const ended = this.#caller
    return (work) =>
      Effect.suspend(() => (this.#life.open ? Effect.raceFirst(Deferred.await(ended), work) : Effect.fail(closed())))
  }

  readonly act = <Name extends ActionName>(
    name: Name,
    input: InputOf<Name>,
    connection?: string,
  ): Work<ReplyOf<Name>> =>
    Effect.suspend(() => {
      const asked =
        !onlyReads[name] && input.changeId === undefined ? { ...input, changeId: this.freshChangeId() } : input
      const arrives: Work<Schema.Codec<ReplyOf<Name>, unknown>> = this.#replies[name]
      if (!onlyReads[name])
        return Effect.flatMap(this.#fitting(name, asked, connection), (answer) =>
          Effect.flatMap(arrives, (reply) => this.read(answer, reply)),
        )
      const still = this.caller()
      Effect.runFork(Effect.ignore(arrives))
      return Effect.flatMap(this.#fitting(name, asked, connection), (answer) =>
        Effect.flatMap(still(arrives), (reply) => this.read(answer, reply)),
      )
    })
  readonly basis = (id: string, what: 'outline' | 'items' = 'outline'): Work<typeof Basis.Type> =>
    this.ask('fetch', { id, what, limit: 1 }, Basis)
  readonly ask = <Reply>(
    action: string,
    input: Readonly<Record<string, unknown>>,
    reply: Schema.Codec<Reply, unknown>,
    connection?: string,
  ): Work<Reply> =>
    action in onlyReads
      ? Effect.flatMap(this.#fitting(action, input, connection), (answer) => this.read(answer, reply))
      : Effect.fail(new Failure({ reason: 'invalid', message: `There is no action called ${action}` }))
  readonly send = (asked: Asked): Work<Answered> =>
    Effect.suspend(() => {
      const ask = Effect.suspend(() => this.#door.ask(asked)),
        isSafeToStop = asked.method === 'GET' || asked.onlyReads === true
      return Effect.flatMap(this.caller()(patiently(isSafeToStop ? ask : goesOnAlone(ask))), (answer) =>
        this.#checked(answer),
      )
    })
  readonly read = <Reply>(answer: Answered, schema: Schema.Codec<Reply, unknown>): Work<Reply> =>
    Effect.suspend(() => {
      const reply = readAs(schema, readJson(answer.text()))
      return Result.isFailure(reply) ? Effect.fail(unreadable()) : Effect.succeed(reply.success)
    })

  #fitting(action: string, input: object, connection: string | undefined): Work<Answered> {
    const asked: Readonly<Record<string, unknown>> = { ...input },
      ask = (body: object): Work<Answered> =>
        this.send({
          method: 'POST',
          path: `/v1/${action}`,
          body: JSON.stringify(body),
          connection,
          onlyReads: reading.has(action),
        }),
      askLess = (failure: Failure): Work<Answered> =>
        Effect.gen({ self: this }, function* () {
          const server = yield* Effect.catchTag(this.#server, 'Failure', () => Effect.undefined),
            fits = server === undefined ? undefined : yield* Effect.fromResult(fitted(server, action, asked))
          return yield* fits === undefined ? Effect.fail(failure) : ask(fits)
        })
    return this.caller()(
      Effect.catchTag(ask(asked), 'Failure', (failure) =>
        mayBeOlder.includes(failure.reason) ? askLess(failure) : Effect.fail(failure),
      ),
    )
  }
  #describes(): Work<Described> {
    return onceUntilItFails(
      Effect.flatMap(this.send({ method: 'GET', path: '/v1/description' }), (answer) => this.read(answer, Described)),
    )
  }
  #checked(answer: Answered): Work<Answered> {
    if (answer.status >= 200 && answer.status < 300) return Effect.succeed(answer)
    const said = Result.getOrUndefined(readAs(Wrong, readJson(answer.text())))
    const reason = said?.reason ?? said?.refused ?? said?.code ?? reasonOf(answer.status)
    if (answer.status === 401) this.#signedOut(reason === 'closed' ? said?.message : undefined)
    return Effect.fail(
      new Failure({
        reason: reason === 'no_session' || reason === 'closed' ? 'signed_out' : reason,
        message: said?.message ?? messageOf(answer.status),
      }),
    )
  }
}
