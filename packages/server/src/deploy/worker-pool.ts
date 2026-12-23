import { fork, type ChildProcess } from 'node:child_process'
import { refuse, type Refusal } from '@office/core'
import type { TaskName, Tasks, Workshop } from '../artifacts/workbench.ts'
import { limits } from '../access/limits.data.ts'
import { FairLine, sharesOf } from '../store/db/fair-line.ts'
import { after } from './lifetime.ts'
import { workerEntry, type WorkerEntry } from './worker-entry.ts'
import type { Ready, Told } from './work-for.ts'

export interface PoolOptions {
  readonly entry: URL
  readonly gives?: unknown
  readonly report: (error: unknown) => void
  readonly workers?: number
  readonly boardFrames?: boolean
  readonly contactTables?: boolean
  readonly scalarFields?: boolean
  readonly pdfPages?: boolean
  readonly recordOutlines?: boolean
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

class Hand {
  readonly #worker: ChildProcess
  readonly #providers: {
    readonly boardFrames?: true
    readonly contactTables?: true
    readonly scalarFields?: true
    readonly pdfPages?: true
    readonly recordOutlines?: true
  }
  readonly #exited: Promise<void>
  readonly #limits: Limits
  #end: ((ended: Ended<never>) => void) | undefined
  readonly #ready: Promise<Ended<never> | Ready>
  #isGone = false
  #lastPaper = ''
  #waitedToStart = 0
  #didWork = false
  readonly socket: string | undefined
  constructor(
    { entry, gives, boardFrames, contactTables, scalarFields, pdfPages, recordOutlines }: PoolOptions,
    limits: Limits,
    socket: string | undefined,
  ) {
    this.socket = socket
    this.#providers = {
      ...(boardFrames === true ? { boardFrames: true } : {}),
      ...(pdfPages === true ? { pdfPages: true } : {}),
      ...(contactTables === true ? { contactTables: true } : {}),
      ...(contactTables === true && scalarFields === true ? { scalarFields: true } : {}),
      ...(contactTables === true && scalarFields === true && recordOutlines === true ? { recordOutlines: true } : {}),
    }
    this.#limits = limits
    this.#worker = fork(
      socket === undefined
        ? new URL('./worker-process.ts', import.meta.url)
        : new URL('./worker-bridge.ts', import.meta.url),
      [],
      {
        execArgv: ['--no-env-file', '--no-install'],
        serialization: 'advanced',
        env: { BUN_BE_BUN: '1', BUN_JSC_useFTLJIT: 'false' },
        stdio: ['ignore', 'ignore', 'inherit', 'ipc'],
      },
    )
    this.#worker.unref()
    this.#worker.on('error', (error) => {
      this.#over({ kind: 'died', error })
    })
    this.#exited = new Promise((done) => {
      this.#worker.once('close', (code) => {
        this.#over(
          code === 79 && socket !== undefined
            ? { kind: 'unavailable' }
            : code === 78
              ? { kind: 'stopped', by: 'memory' }
              : { kind: 'died', error: new Error('A worker ended by itself with ' + String(code)) },
        )
        done()
      })
    })
    const { promise, resolve } = Promise.withResolvers<Ended<never> | Ready>()
    this.#worker.once('message', (its: Ready) => {
      resolve(its)
    })
    this.#end = resolve
    this.#ready = promise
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
  async stop(by: 'time' | 'closing'): Promise<void> {
    this.#over({ kind: 'stopped', by })
    if (this.#worker.exitCode === null) this.#worker.kill('SIGKILL')
    await this.#exited
  }

  async carryOut<K extends TaskName>(name: K, takes: Tasks[K]['takes']): Promise<Ended<Tasks[K]['gives']>> {
    const { promise, resolve } = Promise.withResolvers<Ended<Tasks[K]['gives']>>(),
      worker = this.#worker,
      { seconds } = this.#limits
    this.#lastPaper = paperIn(takes)
    worker.ref()
    const began = await this.#started()
    if (began.kind !== 'ready') {
      worker.unref()
      return began
    }
    if (this.isGone) return { kind: 'died', error: new Error('This worker had ended before') }
    this.#end = resolve
    worker.once('message', resolve)
    worker.send({ name, takes, ...this.#providers })
    const made = await this.#within(seconds, promise)
    this.#end = undefined
    this.#didWork = true
    worker.off('message', resolve)
    worker.unref()
    return made
  }
  async #started(): Promise<Ended<never> | Ready> {
    const { promise, resolve } = Promise.withResolvers<Ended<never>>(),
      stopClock = after(this.#limits.secondsToStart * 1000, () => {
        resolve({ kind: 'starting' })
      })
    const its = await Promise.race([this.#ready, promise])
    stopClock()
    if (its.kind === 'starting' && ++this.#waitedToStart >= triesToStart) await this.stop('closing')
    return its
  }
  async #within<T>(seconds: number, its: Promise<T>): Promise<T> {
    const stopClock = after(seconds * 1000, () => {
      void this.stop('time')
    })
    try {
      return await its
    } finally {
      stopClock()
    }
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
  #entry: Promise<WorkerEntry> | undefined
  constructor(options: PoolOptions) {
    const { seconds = 60, secondsToStart = 30, megabytes = 2048, report } = options
    const sockets = options.sockets
    if (
      sockets !== undefined &&
      (sockets.length === 0 ||
        sockets.length !== (options.workers ?? limits.atOnce.workers) ||
        new Set(sockets).size !== sockets.length ||
        sockets.some((path) => !path.startsWith('/')))
    )
      throw new Error('Use one private socket per worker')
    this.#options = sockets === undefined ? options : { ...options, sockets: [...sockets] }
    this.#line = new FairLine(sharesOf(options.workers ?? limits.atOnce.workers, limits.shareOfWorkers))
    this.#limits = { seconds, secondsToStart, megabytes, report }
  }

  readonly run = async <K extends TaskName>(
    name: K,
    takes: Tasks[K]['takes'],
    whose: readonly string[],
  ): Promise<Tasks[K]['gives'] | Refusal> => {
    if (this.#isClosed) return refuse('again', 'This server is stopping. Try again in a minute')
    const { mayWait = limits.atOnce.waitingForWorkers } = this.#options,
      paper = paperIn(takes)
    if (
      this.#line.waiting() >= mayWait ||
      this.#line.waiting(whose.slice(0, 1)) >= limits.atOnce.waitingForWorkersOfOneOrganisation ||
      (whose.length > 1 && this.#line.waiting(whose) >= limits.atOnce.waitingForWorkersOfOnePerson)
    )
      return refuse('again', 'This server is busy with many large files. Try again in a minute')
    const done = await this.#line.turn(whose)
    try {
      return await this.#carryOut(name, takes, paper, 'first')
    } finally {
      done()
    }
  }
  async #carryOut<K extends TaskName>(
    name: K,
    takes: Tasks[K]['takes'],
    paper: string,
    which: 'first' | 'last',
  ): Promise<Tasks[K]['gives'] | Refusal> {
    const { seconds, secondsToStart, megabytes, report } = this.#limits
    this.#entry ??=
      this.#options.sockets === undefined
        ? workerEntry(this.#options.entry)
        : Promise.resolve({ file: this.#options.entry })
    const { file } = await this.#entry
    if (this.#isClosed) return refuse('again', 'This server is stopping. Try again in a minute')
    const hand = which === 'first' ? this.#pick(paper, file) : this.#newHand(file)
    const { didWork } = hand
    this.#busy.add(hand)
    let ended: Ended<Tasks[K]['gives']>
    try {
      ended = await hand.carryOut(name, takes)
    } catch (error) {
      await hand.stop('closing')
      throw error
    } finally {
      this.#busy.delete(hand)
    }
    if (!hand.isGone) this.#idle.push(hand)
    if (which === 'first' && didWork && ended.kind === 'stopped' && ended.by === 'memory')
      return this.#carryOut(name, takes, paper, 'last')
    if ('reports' in ended) for (const line of ended.reports) report(new Error(line))
    switch (ended.kind) {
      case 'made':
        return ended.made
      case 'refused':
        return refuse(ended.refused, ended.message)
      case 'failed':
        throw new Error(`The work "${name}" failed in a worker. The report before this says why`)
      case 'died':
        throw new Error(`A worker died during the work "${name}"`, { cause: ended.error })
      case 'unavailable':
        return refuse('again', 'An isolated file worker is unavailable. Try again in a minute')
      case 'starting':
        report(new Error(`A worker was not ready after ${secondsToStart} seconds. This computer has too much to do`))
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
                `This file is too large or too complicated for this server. We stopped after ${megabytes} MB of memory. Split it into smaller files, and try again`,
              )
    }
  }
  readonly close = async (): Promise<void> => {
    this.#isClosed = true
    this.#line.letAllGo()
    await Promise.all([...this.#idle.splice(0), ...this.#busy].map((hand) => hand.stop('closing')))
    await (await this.#entry)?.remove?.()
  }
  #pick(paper: string, entry: URL): Hand {
    const ready = this.#idle.splice(0).filter((h) => !h.isGone),
      at = Math.max(
        0,
        ready.findIndex((h) => paper !== '' && h.lastPaper === paper),
      ),
      [hand] = ready.splice(at, 1)
    this.#idle.push(...ready)
    return hand ?? this.#newHand(entry)
  }
  #newHand(entry: URL): Hand {
    const sockets = this.#options.sockets,
      used = new Set([...this.#busy, ...this.#idle].filter((h) => !h.isGone).map((h) => h.socket))
    if (sockets === undefined) return new Hand({ ...this.#options, entry }, this.#limits, undefined)
    for (let attempt = 0; attempt < sockets.length; attempt++) {
      const socket = sockets[this.#nextSocket]
      this.#nextSocket = (this.#nextSocket + 1) % sockets.length
      if (socket !== undefined && !used.has(socket)) return new Hand({ ...this.#options, entry }, this.#limits, socket)
    }
    throw new Error('No isolated worker available for this turn')
  }
}
