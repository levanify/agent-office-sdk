import { Worker } from 'node:worker_threads'
import { refuse, type Refusal } from '@office/core'
import type { TaskName, Tasks, Workshop } from '../artifacts/workbench.ts'
import { limits } from '../access/limits.data.ts'
import { FairLine, sharesOf } from '../store/db/fair-line.ts'
import { after, every } from './lifetime.ts'
import type { Ready, Told } from './work-for.ts'

export interface PoolOptions {
  readonly entry: URL
  readonly gives?: unknown
  readonly report: (error: unknown) => void
  readonly workers?: number
  readonly seconds?: number
  readonly secondsToStart?: number
  readonly megabytes?: number
  readonly mayWait?: number
}
interface Limits { readonly seconds: number; readonly secondsToStart: number; readonly megabytes: number; readonly report: (error: unknown) => void }
type Ended<T> = Told<T> | { readonly kind: 'stopped'; readonly by: 'time' | 'memory' | 'closing' } | { readonly kind: 'died'; readonly error: unknown } | { readonly kind: 'starting' }
const million = 1024 * 1024, lookEvery = 500, triesToStart = 10

class Hand {
  readonly #worker: Worker
  readonly #limits: Limits
  #end: ((ended: Ended<never>) => void) | undefined
  readonly #ready: Promise<Ended<never> | Ready>
  #isGone = false
  #lastPaper = ''
  #waitedToStart = 0
  constructor({ entry, gives }: PoolOptions, limits: Limits) {
    this.#limits = limits
    this.#worker = new Worker(entry, { workerData: gives, resourceLimits: { maxOldGenerationSizeMb: limits.megabytes } })
    this.#worker.unref()
    this.#worker.on('error', (error: Error & { readonly code?: string }) => { this.#over(error.code === 'ERR_WORKER_OUT_OF_MEMORY' ? { kind: 'stopped', by: 'memory' } : { kind: 'died', error }) })
    this.#worker.on('exit', (code) => { this.#over({ kind: 'died', error: new Error(`A worker ended by itself with ${code}`) }) })
    const { promise, resolve } = Promise.withResolvers<Ended<never> | Ready>()
    this.#worker.once('message', (its: Ready) => { resolve(its) })
    this.#end = resolve
    this.#ready = promise
  }
  get isGone(): boolean { return this.#isGone }
  get lastPaper(): string { return this.#lastPaper }
  #over(ended: Ended<never>): void { this.#isGone = true; this.#end?.(ended) }
  async stop(by: 'time' | 'memory' | 'closing'): Promise<void> { this.#over({ kind: 'stopped', by }); await this.#worker.terminate() }

  async carryOut<K extends TaskName>(name: K, takes: Tasks[K]['takes']): Promise<Ended<Tasks[K]['gives']>> {
    const { promise, resolve } = Promise.withResolvers<Ended<Tasks[K]['gives']>>(), worker = this.#worker, { seconds, megabytes } = this.#limits
    this.#lastPaper = paperIn(takes)
    worker.ref()
    const began = await this.#started()
    if (began.kind !== 'ready') { worker.unref(); return began }
    if (this.isGone) return { kind: 'died', error: new Error('This worker had ended before') }
    const stopLooking = every(lookEvery, () => { void this.#weigh(megabytes) })
    this.#end = resolve
    worker.once('message', resolve)
    worker.postMessage({ name, takes })
    const made = await this.#within(seconds, promise)
    stopLooking()
    this.#end = undefined
    worker.off('message', resolve)
    worker.unref()
    return made
  }
  async #started(): Promise<Ended<never> | Ready> {
    const { promise, resolve } = Promise.withResolvers<Ended<never>>(), stopClock = after(this.#limits.secondsToStart * 1000, () => { resolve({ kind: 'starting' }) })
    const its = await Promise.race([this.#ready, promise])
    stopClock()
    if (its.kind === 'starting' && ++this.#waitedToStart >= triesToStart) await this.stop('closing')
    return its
  }
  async #within<T>(seconds: number, its: Promise<T>): Promise<T> {
    const stopClock = after(seconds * 1000, () => { void this.stop('time') })
    try { return await its } finally { stopClock() }
  }
  async #weigh(megabytes: number): Promise<void> {
    const { report } = this.#limits
    try {
      const { used_heap_size: used, external_memory: outside } = await this.#worker.getHeapStatistics()
      if (used + outside > megabytes * million && !this.isGone) await this.stop('memory')
    } catch (error) { if (error instanceof Error && 'code' in error && error.code === 'ERR_WORKER_NOT_RUNNING') return; report(error) }
  }
}

const paperIn = (takes: Tasks[TaskName]['takes']): string => ('of' in takes ? takes.of.name : 'after' in takes ? takes.after.name : '')
export class WorkerPool implements Workshop {
  readonly #options: PoolOptions
  readonly #limits: Limits
  readonly #idle: Hand[] = []
  readonly #busy = new Set<Hand>()
  readonly #line: FairLine
  #isClosed = false
  constructor(options: PoolOptions) {
    const { seconds = 60, secondsToStart = 30, megabytes = 2048, report } = options
    this.#options = options
    this.#line = new FairLine(sharesOf(options.workers ?? limits.atOnce.workers, limits.shareOfWorkers))
    this.#limits = { seconds, secondsToStart, megabytes, report }
  }

  readonly run = async <K extends TaskName>(name: K, takes: Tasks[K]['takes'], whose: readonly string[]): Promise<Tasks[K]['gives'] | Refusal> => {
    const { mayWait = limits.atOnce.waitingForWorkers } = this.#options, paper = paperIn(takes)
    if (this.#line.waiting() >= mayWait || this.#line.waiting(whose[0]) >= limits.atOnce.waitingForWorkersOfOneOrganisation) return refuse('again', 'This server is busy with many large files. Try again in a minute')
    const done = await this.#line.turn(whose)
    try { return await this.#carryOut(name, takes, paper, this.#limits) } finally { done() }
  }
  async #carryOut<K extends TaskName>(name: K, takes: Tasks[K]['takes'], paper: string, { seconds, secondsToStart, megabytes, report }: Limits): Promise<Tasks[K]['gives'] | Refusal> {
    if (this.#isClosed) return refuse('again', 'This server is stopping. Try again in a minute')
    const hand = this.#pick(paper)
    this.#busy.add(hand)
    const ended = await hand.carryOut(name, takes)
    this.#busy.delete(hand)
    if (!hand.isGone) this.#idle.push(hand)
    if ('reports' in ended) for (const line of ended.reports) report(new Error(line))
    switch (ended.kind) {
      case 'made': return ended.made
      case 'refused': return refuse(ended.refused, ended.message)
      case 'failed': throw new Error(`The work "${name}" failed in a worker. The report before this says why`)
      case 'died': throw new Error(`A worker died during the work "${name}"`, { cause: ended.error })
      case 'starting': report(new Error(`A worker was not ready after ${secondsToStart} seconds. This computer has too much to do`)); return refuse('again', 'This server is very busy at the moment. Try again in a minute')
      case 'stopped': return ended.by === 'closing' ? refuse('again', 'This server is stopping. Try again in a minute') : ended.by === 'time' ? refuse('took_too_long', `This took longer than ${seconds} seconds, so we stopped, and nothing was changed. The server may be busy at the moment. Try again. If this happens again, split the file into smaller ones`) : refuse('too_large', `This file is too large or too complicated for this server. We stopped after ${megabytes} MB of memory. Split it into smaller files, and try again`)
    }
  }
  readonly close = async (): Promise<void> => {
    this.#isClosed = true
    this.#line.letAllGo()
    await Promise.all([...this.#idle.splice(0), ...this.#busy].map((hand) => hand.stop('closing')))
  }
  #pick(paper: string): Hand {
    const ready = this.#idle.splice(0).filter((h) => !h.isGone), at = Math.max(0, ready.findIndex((h) => paper !== '' && h.lastPaper === paper)), [hand] = ready.splice(at, 1)
    this.#idle.push(...ready)
    return hand ?? new Hand(this.#options, this.#limits)
  }
}
