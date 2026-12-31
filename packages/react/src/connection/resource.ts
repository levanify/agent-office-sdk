import { Effect, Fiber } from 'effect'
import { Lifetime } from '@office/draw/editor'
import { begin } from '@office/draw/editor/effect'
import { isUnreached, type Problem } from './failure.ts'
import { settled, type Work } from './page-runner.ts'
import { saysTheSame } from './same.ts'
import { Store } from './store.ts'

export type Loaded<T> =
  | { readonly state: 'loading' }
  | { readonly state: 'ready'; readonly value: T }
  | { readonly state: 'failed'; readonly failure: Problem }

type Soon<T> = (part: T) => void
const minute = 60_000
const justNow = 5_000
export class Resource<T> {
  readonly #load: (soon: Soon<T>) => Work<T>
  readonly #store: Store<Loaded<T>>
  #round = 0
  #used = false
  #asked: number | undefined
  #isPart = false
  readonly #asking = new Set<Fiber.Fiber<void>>()
  constructor(load: (soon: Soon<T>) => Work<T>, staysFresh = false) {
    this.#load = load
    this.#store = new Store<Loaded<T>>({ state: 'loading' }, () => {
      const life = new Lifetime()
      this.#used = true
      this.near()
      if (staysFresh)
        begin(
          Effect.forever(
            Effect.delay(
              Effect.sync(() => {
                begin(this.refresh)
              }),
              minute,
            ),
          ),
          life,
        )
      return () => {
        life.close()
        this.expire()
      }
    })
  }
  get watched(): boolean {
    return this.#store.watched
  }
  get finished(): boolean {
    return this.#used && !this.#store.watched
  }
  readonly view = (): Loaded<T> => this.#store.view()
  get subscribe(): Store<Loaded<T>>['subscribe'] {
    return this.#store.subscribe
  }
  readonly near = (): void => {
    if (this.#asked === undefined || performance.now() - this.#asked > justNow) begin(this.refresh)
  }
  readonly expire = (): void => {
    this.#round++
    this.#asked = undefined
    for (const fiber of this.#asking) fiber.interruptUnsafe()
  }
  readonly clear = (): void => {
    this.expire()
    this.#store.put({ state: 'loading' })
    if (this.#store.watched) begin(this.refresh)
  }
  readonly refresh: Effect.Effect<void> = Effect.suspend(() => {
    const round = ++this.#round
    this.#asked = performance.now()
    const soon = (part: T): void => {
      if (round === this.#round && this.#store.view().state !== 'ready') {
        this.#isPart = true
        this.#store.put({ state: 'ready', value: part })
      }
    }
    return settled(Effect.suspend(() => this.#load(soon))).pipe(
      Effect.match({
        onSuccess: (value): Loaded<T> => ({ state: 'ready', value }),
        onFailure: (failure): Loaded<T> => ({ state: 'failed', failure }),
      }),
      Effect.map((next) => {
        if (round === this.#round) this.#answered(next)
      }),
      Effect.forkDetach({ startImmediately: true }),
      Effect.flatMap((fiber) => {
        this.#asking.add(fiber)
        fiber.addObserver(() => this.#asking.delete(fiber))
        return Effect.asVoid(Fiber.await(fiber))
      }),
    )
  })
  #answered(next: Loaded<T>): void {
    const now = this.#store.view()
    if (next.state === 'failed') this.#asked = undefined
    if (next.state === 'failed' && isUnreached(next.failure) && now.state === 'ready' && !this.#isPart) return
    this.#isPart = false
    if (next.state !== 'ready' || now.state !== 'ready' || !saysTheSame(next.value, now.value)) this.#store.put(next)
  }
}

export class Shelf<T> {
  readonly #all = new Map<string, Resource<T>>()
  readonly #load: (key: string, soon: Soon<T>) => Work<T>
  readonly #staysFresh: boolean
  constructor(load: (key: string, soon: Soon<T>) => Work<T>, staysFresh = false) {
    this.#load = load
    this.#staysFresh = staysFresh
  }
  readonly of = (key: string): Resource<T> => {
    const there = this.#all.get(key)
    if (there !== undefined) return there
    const made = new Resource<T>((soon) => this.#load(key, soon), this.#staysFresh)
    this.#all.set(key, made)
    return made
  }
  readonly near = (key: string): void => {
    const there = this.of(key)
    if (there.view().state === 'loading') there.near()
  }
  readonly clear = (wanted: (key: string) => boolean = () => true): void => {
    for (const [key, resource] of this.#all)
      if (wanted(key)) {
        resource.clear()
        if (!resource.watched) this.#all.delete(key)
      }
  }
  readonly expire = (): void => {
    for (const resource of this.#all.values()) resource.expire()
  }
  readonly isWatched = (key: string): boolean => this.#all.get(key)?.watched === true
  get watched(): readonly string[] {
    return [...this.#all.keys()].filter(this.isWatched)
  }
  readonly refresh = (wanted: (key: string) => boolean = () => true): Effect.Effect<void> =>
    Effect.suspend(() => {
      for (const [key, resource] of this.#all) {
        if (resource.finished) this.#all.delete(key)
        else if (!resource.watched && wanted(key)) resource.expire()
      }
      return Effect.forEach(
        [...this.#all].filter(([key, resource]) => resource.watched && wanted(key)),
        ([, resource]) => resource.refresh,
        { concurrency: 'unbounded', discard: true },
      )
    })
}

export class Scope {
  readonly #all: { readonly expire: () => void; readonly clear: () => void }[] = []
  resource<T>(load: Work<T>, staysFresh = false): Resource<T> {
    const made = new Resource(() => load, staysFresh)
    this.#all.push(made)
    return made
  }
  shelf<T>(load: (key: string, soon: Soon<T>) => Work<T>, staysFresh = false): Shelf<T> {
    const made = new Shelf(load, staysFresh)
    this.#all.push({
      expire: made.expire,
      clear: () => {
        made.clear()
      },
    })
    return made
  }
  store<T>(first: T): Store<T> {
    const made = new Store(first)
    this.#all.push({
      expire: () => undefined,
      clear: () => {
        made.put(first)
      },
    })
    return made
  }
  expire(): void {
    for (const each of this.#all) each.expire()
  }
  clear(): void {
    for (const each of this.#all) each.clear()
  }
}
