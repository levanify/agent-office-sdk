import { Deferred, Effect, Schema } from 'effect'
import { fork, type ChildProcess } from 'node:child_process'
import { refuse, type Refusal } from '@office/core'
import type { TaskName, Tasks, Workshop } from '../artifacts/workbench.ts'
import { limits } from '../access/limits.data.ts'
import { FairLine, sharesOf } from '../store/db/fair-line.ts'
import { asItCame } from '../store/db/trouble.ts'
import { secondsFor, usualMegabytes } from './worker-memory.ts'
import { socketsFor } from './worker-sockets.ts'
import { workerRuntime } from './worker-runtime.ts'
import { workerEntry, type WorkerEntry } from './worker-entry.ts'
import type { Ready, Told } from './work-for.ts'

export interface PoolOptions {
  readonly entry: URL
  readonly gives?: unknown
  readonly report: (error: unknown) => void
  readonly workers?: number
  readonly pdfPages?: boolean
  readonly sockets?: readonly string[]
  readonly seconds?: number
  readonly secondsToStart?: number
  readonly megabytes?: number
  readonly mayWait?: number
}
interface Limits {
  readonly seconds: number
  readonly secondsToStart: number
  readonly megabytes: number
  readonly report: (error: unknown) => void
}
type Ended<T> =
  | Told<T>
  | { readonly kind: 'stopped'; readonly by: 'time' | 'memory' | 'closing' }
  | { readonly kind: 'died'; readonly error: unknown }
  | { readonly kind: 'starting' | 'unavailable' }
const triesToStart = 10

class WorkerTrouble extends Schema.TaggedError<WorkerTrouble, { readonly brand: unique symbol }>()('WorkerTrouble', {
  message: Schema.String,
}) {}
const trouble = (message: string): WorkerTrouble => new WorkerTrouble({ message })

class Hand {
  readonly #worker: ChildProcess
  readonly #providers: {
    readonly pdfPages?: true
  }
  readonly #exited = Deferred.makeUnsafe<void>()
  readonly #ready = Deferred.makeUnsafe<Ended<never> | Ready>()
  readonly #limits: Limits
  #end: ((ended: Ended<never>) => void) | undefined
  #isGone = false
  #lastPaper = ''
  #waitedToStart = 0
  #didWork = false
  readonly socket: string | undefined
  constructor({ entry, gives, pdfPages }: PoolOptions, limits: Limits, socket: string | undefined) {
    this.socket = socket
    this.#providers = pdfPages === true ? { pdfPages: true } : {}
    this.#limits = limits
    this.#worker = fork(
      socket === undefined
        ? new URL('./worker-process.ts', import.meta.url)
        : new URL('./worker-bridge.ts', import.meta.url),
      [],
      workerRuntime(limits.megabytes),
    )
    this.#worker.unref()
    this.#worker.on('error', (error) => {
      this.#over({ kind: 'died', error })
    })
    this.#worker.once('close', (code) => {
      this.#over(
        code === 79 && socket !== undefined
          ? { kind: 'unavailable' }
          : code === 78
            ? { kind: 'stopped', by: 'memory' }
            : { kind: 'died', error: trouble('A worker ended by itself with ' + String(code)) },
      )
      Deferred.doneUnsafe(this.#exited, Effect.void)
    })
    const began = (its: Ended<never> | Ready): void => {
      Deferred.doneUnsafe(this.#ready, Effect.succeed(its))
    }
    this.#worker.once('message', began)
    this.#end = began
    this.#worker.send(socket === undefined ? { entry: entry.href, gives, megabytes: limits.megabytes } : { socket })
  }
  get isGone(): boolean {
    return this.#isGone
  }
  get didWork(): boolean {
    return this.#didWork
  }
  get lastPaper(): string {
    return this.#lastPaper
  }
  #over(ended: Ended<never>): void {
    this.#isGone = true
    this.#end?.(ended)
  }
  #kill(by: 'time' | 'closing'): void {
    this.#over({ kind: 'stopped', by })
    if (this.#worker.exitCode === null) this.#worker.kill('SIGKILL')
  }
  stop(by: 'closing'): Effect.Effect<void> {
    return Effect.suspend(() => {
      this.#kill(by)
      return Deferred.await(this.#exited)
    })
  }

  carryOut<K extends TaskName>(name: K, takes: Tasks[K]['takes']): Effect.Effect<Ended<Tasks[K]['gives']>> {
    return Effect.gen({ self: this }, function* () {
      this.#lastPaper = paperIn(takes)
      this.#worker.ref()
      const began = yield* this.#started()
      if (began.kind !== 'ready') return began
      const made = yield* this.#asked(name, takes)
      this.#didWork = true
      return made
    }).pipe(Effect.ensuring(Effect.sync(() => this.#worker.unref())))
  }
  #started(): Effect.Effect<Ended<never> | Ready> {
    return Deferred.await(this.#ready).pipe(
      Effect.timeoutOrElse({
        duration: this.#limits.secondsToStart * 1000,
        orElse: () => {
          const late: Ended<never> = { kind: 'starting' }
          return ++this.#waitedToStart >= triesToStart ? Effect.as(this.stop('closing'), late) : Effect.succeed(late)
        },
      }),
    )
  }
  #asked<K extends TaskName>(name: K, takes: Tasks[K]['takes']): Effect.Effect<Ended<Tasks[K]['gives']>> {
    return Effect.callback<Ended<Tasks[K]['gives']>>((resume) => {
      const worker = this.#worker
      if (this.#isGone) {
        resume(Effect.succeed({ kind: 'died', error: trouble('This worker had ended before') }))
        return
      }
      const forget = (): void => {
          this.#end = undefined
          worker.off('message', told)
        },
        told = (its: Ended<Tasks[K]['gives']>): void => {
          forget()
          resume(Effect.succeed(its))
        }
      this.#end = told
      worker.once('message', told)
      worker.send({ name, takes, ...this.#providers })
      return Effect.sync(forget)
    }).pipe(
      Effect.timeoutOrElse({
        duration: this.#limits.seconds * 1000,
        orElse: () =>
          Effect.sync((): Ended<never> => {
            this.#kill('time')
            return { kind: 'stopped', by: 'time' }
          }),
      }),
    )
  }
}

const paperIn = (takes: Tasks[TaskName]['takes']): string =>
  'of' in takes ? takes.of.name : 'after' in takes ? takes.after.name : ''
export class WorkerPool implements Workshop {
  readonly #options: PoolOptions
  readonly #limits: Limits
  readonly #idle: Hand[] = []
  readonly #busy = new Set<Hand>()
  readonly #line: FairLine
  #isClosed = false
  #nextSocket = 0
  #entry: Effect.Effect<WorkerEntry> | undefined
  constructor(options: PoolOptions) {
    const { megabytes = usualMegabytes, seconds = secondsFor(megabytes), secondsToStart = 30, report } = options
    const sockets = socketsFor(options.workers ?? limits.atOnce.workers, options.sockets)
    this.#options = sockets === undefined ? options : { ...options, sockets }
    this.#line = new FairLine(sharesOf(options.workers ?? limits.atOnce.workers, limits.shareOfWorkers))
    this.#limits = { seconds, secondsToStart, megabytes, report }
  }

  readonly run = <K extends TaskName>(
    name: K,
    takes: Tasks[K]['takes'],
    whose: readonly string[],
  ): Effect.Effect<Tasks[K]['gives'] | Refusal> =>
    Effect.suspend(() => {
      if (this.#isClosed) return Effect.succeed(refuse('again', 'This server is stopping. Try again in a minute'))
      const { mayWait = limits.atOnce.waitingForWorkers } = this.#options
      if (
        this.#line.waiting() >= mayWait ||
        this.#line.waiting(whose.slice(0, 1)) >= limits.atOnce.waitingForWorkersOfOneOrganisation ||
        (whose.length > 1 && this.#line.waiting(whose) >= limits.atOnce.waitingForWorkersOfOnePerson)
      )
        return Effect.succeed(refuse('again', 'This server is busy with many large files. Try again in a minute'))
      return Effect.uninterruptibleMask((restore) =>
        Effect.flatMap(restore(this.#line.turn(whose)), (done) =>
          Effect.ensuring(restore(this.#carryOut(name, takes, paperIn(takes), 'first')), done),
        ),
      )
    })
  #carryOut<K extends TaskName>(
    name: K,
    takes: Tasks[K]['takes'],
    paper: string,
    which: 'first' | 'last',
  ): Effect.Effect<Tasks[K]['gives'] | Refusal> {
    return Effect.gen({ self: this }, function* () {
      const { seconds, secondsToStart, megabytes, report } = this.#limits
      const { file } = yield* this.#entryHere()
      if (this.#isClosed) return refuse('again', 'This server is stopping. Try again in a minute')
      const hand = which === 'first' ? this.#pick(paper, file) : this.#newHand(file)
      if (hand === undefined) return yield* Effect.die(new Error('No isolated worker available for this turn'))
      const { didWork } = hand
      this.#busy.add(hand)
      const ended = yield* hand.carryOut(name, takes).pipe(
        Effect.onError(() => hand.stop('closing')),
        Effect.ensuring(Effect.sync(() => this.#busy.delete(hand))),
      )
      if (!hand.isGone) this.#idle.push(hand)
      if (which === 'first' && didWork && ended.kind === 'stopped' && ended.by === 'memory')
        return yield* this.#carryOut(name, takes, paper, 'last')
      if ('reports' in ended) for (const line of ended.reports) report(trouble(line))
      switch (ended.kind) {
        case 'made':
          return ended.made
        case 'refused':
          return refuse(ended.refused, ended.message)
        case 'failed':
          return yield* Effect.die(new Error(`The work "${name}" failed in a worker. The report before this says why`))
        case 'died':
          return yield* Effect.die(new Error(`A worker died during the work "${name}"`, { cause: ended.error }))
        case 'unavailable':
          return refuse('again', 'An isolated file worker is unavailable. Try again in a minute')
        case 'starting':
          report(trouble(`A worker was not ready after ${secondsToStart} seconds. This computer has too much to do`))
          return refuse('again', 'This server is very busy at the moment. Try again in a minute')
        case 'stopped':
          return ended.by === 'closing'
            ? refuse('again', 'This server is stopping. Try again in a minute')
            : ended.by === 'time'
              ? refuse(
                  'took_too_long',
                  `This took longer than ${seconds} seconds, so we stopped, and nothing was changed. The server may be busy at the moment. Try again. If this happens again, split the file into smaller ones`,
                )
              : refuse(
                  'too_large',
                  `This file is too large or too complicated for this server. We stopped after ${megabytes} MB of memory. Split it into smaller files, or ask the people who run the server to raise OFFICE_WORKER_MEMORY`,
                )
      }
    })
  }
  #entryHere(): Effect.Effect<WorkerEntry> {
    const { entry, sockets } = this.#options
    if (sockets !== undefined) return Effect.succeed({ file: entry })
    return Effect.flatMap(Effect.cached(asItCame(workerEntry(entry))), (once) => (this.#entry ??= once))
  }
  readonly close = (): Effect.Effect<void> =>
    Effect.gen({ self: this }, function* () {
      this.#isClosed = true
      this.#line.letAllGo()
      yield* Effect.forEach([...this.#idle.splice(0), ...this.#busy], (hand) => hand.stop('closing'), {
        concurrency: 'unbounded',
        discard: true,
      })
      if (this.#entry !== undefined) yield* (yield* this.#entry).remove ?? Effect.void
    })
  #pick(paper: string, entry: URL): Hand | undefined {
    const ready = this.#idle.splice(0).filter((h) => !h.isGone),
      at = Math.max(
        0,
        ready.findIndex((h) => paper !== '' && h.lastPaper === paper),
      ),
      [hand] = ready.splice(at, 1)
    this.#idle.push(...ready)
    return hand ?? this.#newHand(entry)
  }
  #newHand(entry: URL): Hand | undefined {
    const sockets = this.#options.sockets,
      used = new Set([...this.#busy, ...this.#idle].filter((h) => !h.isGone).map((h) => h.socket))
    if (sockets === undefined) return new Hand({ ...this.#options, entry }, this.#limits, undefined)
    for (let attempt = 0; attempt < sockets.length; attempt++) {
      const socket = sockets[this.#nextSocket]
      this.#nextSocket = (this.#nextSocket + 1) % sockets.length
      if (socket !== undefined && !used.has(socket)) return new Hand({ ...this.#options, entry }, this.#limits, socket)
    }
    return undefined
  }
}
