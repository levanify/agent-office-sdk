import { Lifetime } from '@office/draw/editor'
import { failureFrom, isUnreached, type Failure } from './failure.ts'
import { saysTheSame } from './same.ts'
import { Store } from './store.ts'

export type Loaded<T> = { readonly state: 'loading' } | { readonly state: 'ready'; readonly value: T } | { readonly state: 'failed'; readonly failure: Failure }

type Soon<T> = (part: T) => void
const minute = 60_000
const justNow = 5_000
export class Resource<T> {
  readonly #load: (soon: Soon<T>) => Promise<T>
  readonly #store: Store<Loaded<T>>
  #round = 0
  #used = false
  #asked: number | undefined
  #isPart = false
  constructor(load: (soon: Soon<T>) => Promise<T>, staysFresh = false) {
    this.#load = load
    this.#store = new Store<Loaded<T>>({ state: 'loading' }, () => {
      const life = new Lifetime()
      this.#used = true
      this.near()
      if (staysFresh) life.every(minute, () => { void this.refresh() })
      return () => { life.close(); this.expire() }
    })
  }
  get watched(): boolean { return this.#store.watched }
  get finished(): boolean { return this.#used && !this.#store.watched }
  readonly view = (): Loaded<T> => this.#store.view()
  get subscribe(): Store<Loaded<T>>['subscribe'] { return this.#store.subscribe }
  readonly near = (): void => { if (this.#asked === undefined || performance.now() - this.#asked > justNow) void this.refresh() }
  readonly expire = (): void => { this.#round++; this.#asked = undefined }
  readonly clear = (): void => { this.expire(); this.#store.put({ state: 'loading' }); if (this.#store.watched) void this.refresh() }
  readonly refresh = async (): Promise<void> => {
    const round = ++this.#round
    this.#asked = performance.now()
    const next = await this.#load((part) => { if (round === this.#round && this.#store.view().state !== 'ready') { this.#isPart = true; this.#store.put({ state: 'ready', value: part }) } }).then((value): Loaded<T> => ({ state: 'ready', value }), (error: unknown): Loaded<T> => report(error))
    if (round !== this.#round) return
    const now = this.#store.view()
    if (next.state === 'failed') this.#asked = undefined
    if (next.state === 'failed' && isUnreached(next.failure) && now.state === 'ready' && !this.#isPart) return
    this.#isPart = false
    if (next.state !== 'ready' || now.state !== 'ready' || !saysTheSame(next.value, now.value)) this.#store.put(next)
  }
}
const report = <T>(error: unknown): Loaded<T> => ({ state: 'failed', failure: failureFrom(error) })

export class Shelf<T> {
  readonly #all = new Map<string, Resource<T>>()
  readonly #load: (key: string, soon: Soon<T>) => Promise<T>
  readonly #staysFresh: boolean
  constructor(load: (key: string, soon: Soon<T>) => Promise<T>, staysFresh = false) { this.#load = load; this.#staysFresh = staysFresh }
  readonly of = (key: string): Resource<T> => {
    const there = this.#all.get(key)
    if (there !== undefined) return there
    const made = new Resource<T>((soon) => this.#load(key, soon), this.#staysFresh)
    this.#all.set(key, made)
    return made
  }
  readonly near = (key: string): void => { const there = this.of(key); if (there.view().state === 'loading') there.near() }
  readonly clear = (wanted: (key: string) => boolean = () => true): void => { for (const [key, resource] of this.#all) if (wanted(key)) { resource.clear(); if (!resource.watched) this.#all.delete(key) } }
  readonly isWatched = (key: string): boolean => this.#all.get(key)?.watched === true
  get watched(): readonly string[] { return [...this.#all.keys()].filter(this.isWatched) }
  readonly refresh = async (wanted: (key: string) => boolean = () => true): Promise<void> => {
    for (const [key, resource] of this.#all) { if (resource.finished) this.#all.delete(key); else if (!resource.watched && wanted(key)) resource.expire() }
    await Promise.all([...this.#all].filter(([key, resource]) => resource.watched && wanted(key)).map(([, resource]) => resource.refresh()))
  }
}

export class Scope {
  readonly #all: (() => void)[] = []
  resource<T>(load: () => Promise<T>, staysFresh = false): Resource<T> { const made = new Resource(load, staysFresh); this.#all.push(made.clear); return made }
  shelf<T>(load: (key: string, soon: Soon<T>) => Promise<T>, staysFresh = false): Shelf<T> { const made = new Shelf(load, staysFresh); this.#all.push(() => { made.clear() }); return made }
  store<T>(first: T): Store<T> { const made = new Store(first); this.#all.push(() => { made.put(first) }); return made }
  clear(): void { for (const each of this.#all) each() }
}
