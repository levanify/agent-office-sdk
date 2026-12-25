import type { Calls } from './calls.ts'
import { report, type Failure } from './failure.ts'
import { Store } from './store.ts'
import type { Me, PersonPages, Place } from './person-pages.ts'

export type Signed =
  | { readonly state: 'asking' }
  | { readonly state: 'out'; readonly was: Me | undefined; readonly why?: string; readonly places?: readonly Place[] }
  | { readonly state: 'in'; readonly me: Me }
  | { readonly state: 'unreachable'; readonly failure: Failure; readonly was: Me | undefined }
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
  #asking: Promise<Me | undefined> | undefined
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

  readonly who = (): Promise<Me | undefined> => {
    if (this.me !== undefined) return Promise.resolve(this.me)
    if (this.#around.isRenewing()) return Promise.resolve(undefined)
    this.#asking ??= this.#ask()
    return this.#asking
  }
  readonly again = (): Promise<Me | undefined> => (this.#asking = this.#ask())
  readonly look = async (): Promise<void> => {
    const before = this.me
    if (before === undefined || this.#looking) return
    this.#looking = true
    const now = await this.#pages.me().catch((error: unknown) => report(error, () => undefined))
    this.#looking = false
    if (now !== undefined && this.me === before && JSON.stringify(now) !== JSON.stringify(before)) await this.again()
  }
  readonly ended = (why?: string): void => {
    const { state } = this.#store.view()
    if (state !== 'in' && state !== 'asking' && (state !== 'out' || why === undefined)) return
    this.#outside(this.#begin(), why)
  }
  readonly workIn = async (place: string): Promise<void> => {
    this.#begin()
    await this.#pages.workIn(place)
    await this.again()
  }
  readonly signOut = async (): Promise<void> => {
    await this.#pages.signOut()
    this.#begin()
    this.#store.put({ state: 'out', was: undefined })
  }

  #outside(current: () => boolean, why?: string): void {
    const out = { state: 'out' as const, was: this.#was, ...(why === undefined ? {} : { why }) }
    this.#store.put(out)
    if (this.#around.isRenewing()) return
    this.#pages
      .places()
      .then((places) => {
        if (current() && places.length > 0) this.#store.put({ ...out, places })
      })
      .catch((error: unknown) => {
        report(error, () => undefined)
      })
  }
  async #whoComes(): Promise<Me | undefined> {
    const me = await this.#pages.me(),
      wants = this.#hasLooked ? undefined : this.#around.wants()
    this.#hasLooked = true
    const holds = wants === undefined ? undefined : await this.#pages.holds(wants)
    if (holds === undefined || holds === me?.organisation.id) return me
    await this.#pages.workIn(holds)
    return this.#pages.me()
  }
  #begin(): () => boolean {
    const attempt = ++this.#attempt
    this.#asking = undefined
    return () => this.#attempt === attempt
  }
  async #ask(): Promise<Me | undefined> {
    const current = this.#begin()
    try {
      const me = await this.#whoComes()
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
    } catch (error) {
      return report(error, (failure) => {
        if (!current()) return this.me
        this.#asking = undefined
        this.#store.put({ state: 'unreachable', failure, was: this.#was })
        return undefined
      })
    }
  }
}
