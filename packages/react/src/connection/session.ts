import type { Calls } from './calls.ts'
import { report, type Failure } from './failure.ts'
import { Store } from './store.ts'
import type { Arrival, Me, PersonPages } from './person-pages.ts'

export type Signed =
  | { readonly state: 'asking' }
  | { readonly state: 'out'; readonly again: boolean }
  | { readonly state: 'choosing'; readonly arrival: Arrival }
  | { readonly state: 'in'; readonly me: Me }
  | { readonly state: 'unreachable'; readonly failure: Failure }

export class Session {
  readonly #pages: PersonPages
  readonly #calls: Calls
  readonly #came: (me: Me) => void
  readonly #store = new Store<Signed>({ state: 'asking' })
  #asking: Promise<Me | undefined> | undefined
  constructor(pages: PersonPages, calls: Calls, came: (me: Me) => void) { this.#pages = pages; this.#calls = calls; this.#came = came }
  get view(): Store<Signed>['view'] { return this.#store.view }
  get subscribe(): Store<Signed>['subscribe'] { return this.#store.subscribe }
  get me(): Me | undefined { const now = this.#store.view(); return now.state === 'in' ? now.me : undefined }

  readonly who = (): Promise<Me | undefined> => {
    if (this.me !== undefined) return Promise.resolve(this.me)
    this.#asking ??= this.#ask().finally(() => { this.#asking = undefined })
    return this.#asking
  }
  readonly again = (): Promise<Me | undefined> => { this.#asking = undefined; return this.#ask() }
  readonly ended = (): void => { if (this.#store.view().state === 'in') this.#store.put({ state: 'out', again: true }) }
  readonly signIn = async (email: string, password: string): Promise<void> => { await this.#arrived(await this.#pages.signIn(email, password)) }
  readonly begin = async (key: string, email: string, name: string, password: string): Promise<void> => { await this.#arrived(await this.#pages.begin(key, email, name, password)) }
  readonly choose = async (organisation: string): Promise<void> => { await this.#pages.choose(organisation); await this.#ask() }
  readonly found = async (name: string): Promise<void> => { await this.#pages.found(name); await this.#ask() }
  readonly signOut = async (): Promise<void> => { await this.#pages.signOut(); this.#store.put({ state: 'out', again: false }) }

  async #arrived(arrival: Arrival): Promise<void> {
    const [only, another] = arrival.organisations
    if (only !== undefined && another === undefined) await this.choose(only.id)
    else this.#store.put({ state: 'choosing', arrival })
  }
  async #ask(): Promise<Me | undefined> {
    try {
      const me = await this.#pages.me()
      if (me === undefined) { this.#store.put({ state: 'out', again: false }); return undefined }
      this.#calls.heardGeneration(me.generation)
      const before = this.#store.view().state
      this.#store.put({ state: 'in', me })
      if (before !== 'asking') this.#came(me)
      return me
    } catch (error) {
      report(error, (failure) => { this.#store.put({ state: 'unreachable', failure }) })
      return undefined
    }
  }
}
