import type { Calls } from './calls.ts'
import { report, type Failure } from './failure.ts'
import { Store } from './store.ts'
import type { Arrival, Me, PersonPages } from './person-pages.ts'

export type Signed =
  | { readonly state: 'asking' }
  | { readonly state: 'out'; readonly was: Me | undefined }
  | { readonly state: 'choosing'; readonly arrival: Arrival; readonly was: Me | undefined }
  | { readonly state: 'in'; readonly me: Me }
  | { readonly state: 'unreachable'; readonly failure: Failure; readonly was: Me | undefined }
export interface Around { readonly came: (me: Me) => void; readonly isRenewing: () => boolean }

export class Session {
  readonly #pages: PersonPages
  readonly #calls: Calls
  readonly #around: Around
  readonly #store = new Store<Signed>({ state: 'asking' })
  #asking: Promise<Me | undefined> | undefined
  constructor(pages: PersonPages, calls: Calls, around: Around) { this.#pages = pages; this.#calls = calls; this.#around = around }
  get view(): Store<Signed>['view'] { return this.#store.view }
  get subscribe(): Store<Signed>['subscribe'] { return this.#store.subscribe }
  get me(): Me | undefined { const now = this.#store.view(); return now.state === 'in' ? now.me : undefined }

  get #was(): Me | undefined { const now = this.#store.view(); return now.state === 'in' ? now.me : now.state === 'asking' ? undefined : now.was }

  readonly who = (): Promise<Me | undefined> => {
    if (this.me !== undefined) return Promise.resolve(this.me)
    this.#asking ??= this.#ask().finally(() => { this.#asking = undefined })
    return this.#asking
  }
  readonly again = (): Promise<Me | undefined> => { this.#asking = undefined; return this.#ask() }
  readonly ended = (): void => { const { state } = this.#store.view(); if (state === 'in' || state === 'asking') this.#store.put({ state: 'out', was: this.#was }) }
  readonly signIn = async (email: string, password: string): Promise<void> => { await this.#arrived(await this.#pages.signIn(email, password)) }
  readonly begin = async (key: string, email: string, name: string, password: string): Promise<void> => { await this.#arrived(await this.#pages.begin(key, email, name, password)) }
  readonly choose = async (organisation: string): Promise<void> => { await this.#pages.choose(organisation); await this.#ask() }
  readonly found = async (name: string): Promise<void> => { await this.#pages.found(name); await this.#ask() }
  readonly signOut = async (): Promise<void> => { await this.#pages.signOut(); this.#store.put({ state: 'out', was: undefined }) }

  async #arrived(arrival: Arrival): Promise<void> {
    const [only, another] = arrival.organisations, before = arrival.organisations.find(({ id }) => id === this.#was?.organisation.id) ?? (another === undefined ? only : undefined)
    if (before !== undefined) await this.choose(before.id)
    else this.#store.put({ state: 'choosing', arrival, was: this.#was })
  }
  async #ask(): Promise<Me | undefined> {
    try {
      const me = await this.#pages.me()
      if (me === undefined) { if (!this.#around.isRenewing()) this.#store.put({ state: 'out', was: this.#was }); return undefined }
      this.#calls.heardGeneration(me.generation)
      this.#store.put({ state: 'in', me })
      this.#around.came(me)
      return me
    } catch (error) {
      report(error, (failure) => { this.#store.put({ state: 'unreachable', failure, was: this.#was }) })
      return undefined
    }
  }
}
