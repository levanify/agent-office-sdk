import { Deferred, Effect } from 'effect'
import { begin, startedInto } from '@office/draw/editor/effect'
import type { Calls } from './calls.ts'
import type { Problem } from './failure.ts'
import { settled, type Work } from './page-runner.ts'
import { Store } from './store.ts'
import type { Me, PersonPages, Place } from './person-pages.ts'

export type Signed =
  | { readonly state: 'asking' }
  | { readonly state: 'out'; readonly was: Me | undefined; readonly why?: string; readonly places?: readonly Place[] }
  | { readonly state: 'in'; readonly me: Me }
  | { readonly state: 'unreachable'; readonly failure: Problem; readonly was: Me | undefined }
export interface Around {
  readonly came: (me: Me) => void
  readonly isRenewing: () => boolean
  readonly wants: () => string | undefined
}

export class Session {
  readonly #pages: PersonPages
  readonly #calls: Calls
  readonly #around: Around
  readonly #store = new Store<Signed>({ state: 'asking' })
  #asking: Effect.Effect<Me | undefined> | undefined
  #attempt = 0
  #looking = false
  #hasLooked = false
  constructor(pages: PersonPages, calls: Calls, around: Around) {
    this.#pages = pages
    this.#calls = calls
    this.#around = around
  }
  get view(): Store<Signed>['view'] {
    return this.#store.view
  }
  get subscribe(): Store<Signed>['subscribe'] {
    return this.#store.subscribe
  }
  get me(): Me | undefined {
    const now = this.#store.view()
    return now.state === 'in' ? now.me : undefined
  }

  get #was(): Me | undefined {
    const now = this.#store.view()
    return now.state === 'in' ? now.me : now.state === 'asking' ? undefined : now.was
  }

  readonly who: Effect.Effect<Me | undefined> = Effect.suspend(() => {
    if (this.me !== undefined) return Effect.succeed(this.me)
    if (this.#around.isRenewing()) return Effect.succeed(undefined)
    return this.#asking ?? this.#ask()
  })
  readonly again: Effect.Effect<Me | undefined> = Effect.suspend(() => this.#ask())
  readonly look: Effect.Effect<void> = Effect.suspend(() => {
    const before = this.me
    if (before === undefined || this.#looking) return Effect.void
    this.#looking = true
    return Effect.flatMap(
      Effect.catchTag(settled(this.#pages.me), 'Failure', () => Effect.succeed(undefined)),
      (now) => {
        this.#looking = false
        return now !== undefined && this.me === before && JSON.stringify(now) !== JSON.stringify(before)
          ? this.again
          : Effect.void
      },
    )
  })
  readonly ended = (why?: string): void => {
    const { state } = this.#store.view()
    if (state !== 'in' && state !== 'asking' && (state !== 'out' || why === undefined)) return
    this.#outside(this.#begin(), why)
  }
  readonly workIn = (place: string): Work =>
    Effect.suspend(() => {
      this.#begin()
      return Effect.andThen(this.#pages.workIn(place), Effect.asVoid(this.again))
    })
  readonly signOut: Work = Effect.suspend(() =>
    Effect.map(this.#pages.signOut, () => {
      this.#begin()
      this.#store.put({ state: 'out', was: undefined })
    }),
  )

  #outside(current: () => boolean, why?: string): void {
    const out = { state: 'out' as const, was: this.#was, ...(why === undefined ? {} : { why }) }
    this.#store.put(out)
    if (this.#around.isRenewing()) return
    begin(
      Effect.ignore(
        Effect.map(settled(this.#pages.places), (places) => {
          if (current() && places.length > 0) this.#store.put({ ...out, places })
        }),
      ),
    )
  }
  readonly #whoComes: Work<Me | undefined> = Effect.gen({ self: this }, function* () {
    const me = yield* this.#pages.me,
      wants = this.#hasLooked ? undefined : this.#around.wants()
    this.#hasLooked = true
    const holds = wants === undefined ? undefined : yield* this.#pages.holds(wants)
    if (holds === undefined || holds === me?.organisation.id) return me
    yield* this.#pages.workIn(holds)
    return yield* this.#pages.me
  })
  #begin(): () => boolean {
    const attempt = ++this.#attempt
    this.#asking = undefined
    return () => this.#attempt === attempt
  }
  #ask(): Effect.Effect<Me | undefined> {
    const current = this.#begin()
    const end = Deferred.makeUnsafe<Me | undefined>()
    this.#asking = Deferred.await(end)
    return startedInto(
      end,
      Effect.catchTag(settled(Effect.map(this.#whoComes, (me) => this.#came(current, me))), 'Failure', (failure) =>
        Effect.sync(() => {
          if (!current()) return this.me
          this.#asking = undefined
          this.#store.put({ state: 'unreachable', failure, was: this.#was })
          return undefined
        }),
      ),
    )
  }
  #came(current: () => boolean, me: Me | undefined): Me | undefined {
    if (!current()) return this.me
    this.#asking = undefined
    if (me === undefined) {
      if (!this.#around.isRenewing() && this.#store.view().state !== 'out') this.#outside(current)
      return undefined
    }
    this.#calls.heardGeneration(me.generation)
    this.#store.put({ state: 'in', me })
    this.#around.came(me)
    return me
  }
}
