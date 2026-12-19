import type { Calls } from './calls.ts'
import { report, type Failure } from './failure.ts'
import { Store } from './store.ts'
import type { Arrival, Me, PersonPages } from './person-pages.ts'

export type Signed =
  | { readonly state: 'asking' }
  | { readonly state: 'out'; readonly was: Me | undefined; readonly why?: string }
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
  #attempt = 0
  #looking = false
  constructor(pages: PersonPages, calls: Calls, around: Around) { this.#pages = pages; this.#calls = calls; this.#around = around }
  get view(): Store<Signed>['view'] { return this.#store.view }
  get subscribe(): Store<Signed>['subscribe'] { return this.#store.subscribe }
  get me(): Me | undefined { const now = this.#store.view(); return now.state === 'in' ? now.me : undefined }

  get #was(): Me | undefined { const now = this.#store.view(); return now.state === 'in' ? now.me : now.state === 'asking' ? undefined : now.was }

  readonly who = (): Promise<Me | undefined> => {
    if (this.me !== undefined) return Promise.resolve(this.me)
    if (this.#around.isRenewing()) return Promise.resolve(undefined)
    this.#asking ??= this.#ask()
    return this.#asking
  }
  readonly again = (): Promise<Me | undefined> => this.#asking = this.#ask()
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
    if (state === 'in' || state === 'asking') this.#begin(); else if (state !== 'out' || why === undefined) return
    this.#store.put({ state: 'out', was: this.#was, ...(why === undefined ? {} : { why }) })
  }
  readonly signIn = async (email: string, password: string): Promise<void> => { await this.#arrived(await this.#pages.signIn(email, password)) }
  readonly begin = async (key: string, email: string, name: string, password: string): Promise<void> => { await this.#arrived(await this.#pages.begin(key, email, name, password)) }
  readonly openTrial = async (key: string): Promise<void> => { this.#begin(); await this.#pages.openTrial(key); await this.again() }
  readonly choose = async (organisation: string): Promise<void> => { this.#begin(); await this.#pages.choose(organisation); await this.again() }
  readonly bringBack = async (organisation: string): Promise<void> => { this.#begin(); await this.#pages.bringBack(organisation); await this.again() }
  readonly found = async (name: string): Promise<void> => { this.#begin(); await this.#pages.found(name); await this.again() }
  readonly startOver = (): void => { this.#begin(); this.#store.put({ state: 'out', was: this.#was }) }
  readonly signOut = async (): Promise<void> => { await this.#pages.signOut(); this.#begin(); this.#store.put({ state: 'out', was: undefined }) }

  async #arrived(arrival: Arrival): Promise<void> {
    const [only, another] = arrival.organisations, before = arrival.organisations.find(({ id }) => id === this.#was?.organisation.id) ?? (another === undefined && arrival.closed.length === 0 ? only : undefined)
    if (before !== undefined) await this.choose(before.id)
    else { this.#begin(); this.#store.put({ state: 'choosing', arrival, was: this.#was }) }
  }
  #begin(): () => boolean { const attempt = ++this.#attempt; this.#asking = undefined; return () => this.#attempt === attempt }
  async #ask(): Promise<Me | undefined> {
    const current = this.#begin()
    try {
      const me = await this.#pages.me()
      if (!current()) return this.me
      this.#asking = undefined
      if (me === undefined) { if (!this.#around.isRenewing() && this.#store.view().state !== 'out') this.#store.put({ state: 'out', was: this.#was }); return undefined }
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
