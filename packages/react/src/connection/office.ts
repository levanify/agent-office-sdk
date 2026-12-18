import type { Connection, TakenBack } from './connection.ts'
import { Failure } from './failure.ts'
import { Store } from './store.ts'

export type Screen =
  | { readonly at: 'files'; readonly folder?: string }
  | { readonly at: 'file'; readonly id: string }
  | { readonly at: 'search'; readonly query: string }
  | { readonly at: 'bin' }
  | { readonly at: 'shared' }
  | { readonly at: 'review'; readonly file: string; readonly draft: string }
  | { readonly at: 'approval'; readonly id: string }
  | { readonly at: 'settings' }
export interface OfficeView { readonly tabs: readonly string[]; readonly screen: Screen; readonly marked: ReadonlySet<string>; readonly recent: readonly string[]; readonly cameFrom: Screen }
export interface Selection { readonly file: string; readonly place: string; readonly revision: number }
export interface OfficeSettings { readonly server: string; readonly token?: string | undefined; readonly signIn?: (() => Promise<string>) | undefined }

const kept = 4, lists: ReadonlySet<Screen['at']> = new Set(['files', 'search', 'bin', 'shared'])
const isSame = (a: Screen, b: Screen): boolean => JSON.stringify(a) === JSON.stringify(b)

export class Office {
  readonly settings: OfficeSettings
  readonly #store = new Store<OfficeView>({ tabs: [], screen: { at: 'files' }, marked: new Set(), recent: [], cameFrom: { at: 'files' } })
  readonly #asked = new Map<string, string>()
  readonly places = new Store<Readonly<Record<string, string>>>({})
  #token: string | undefined
  #connection: Connection | undefined
  #joined: (() => void) | undefined
  constructor(settings: OfficeSettings) { this.settings = settings; this.#token = settings.token }
  readonly view = (): OfficeView => this.#store.view()
  get subscribe(): Store<OfficeView>['subscribe'] { return this.#store.subscribe }
  readonly token = (): string | undefined => this.#token

  readonly open = (id: string, place?: string): void => {
    const { tabs, marked, recent, screen, cameFrom } = this.#store.view()
    if (place !== undefined) this.#asked.set(id, place)
    this.#store.put({ tabs: tabs.includes(id) ? tabs : [...tabs, id], screen: { at: 'file', id }, recent: [id, ...recent.filter((r) => r !== id)].slice(0, kept), marked: new Set([...marked].filter((m) => m !== id)), cameFrom: lists.has(screen.at) ? screen : cameFrom })
    this.#connection?.arrive(id)
  }
  readonly offer = (id: string, place?: string): void => {
    const now = this.#store.view()
    if (now.screen.at !== 'file') { this.open(id, place); return }
    if (now.screen.id === id) return
    if (place !== undefined) this.#asked.set(id, place)
    this.#store.put({ ...now, tabs: now.tabs.includes(id) ? now.tabs : [...now.tabs, id], marked: new Set([...now.marked, id]) })
    this.#connection?.offered(id)
  }
  readonly takeBack = async (request: string): Promise<TakenBack> => {
    if (this.#connection === undefined) throw new Failure('not_ready', 'The workspace is not on this page yet')
    return this.#connection.takeBack([request], 'everything from this request')
  }
  readonly close = (id: string): void => {
    const now = this.#store.view(), { tabs, screen, marked, recent } = now, at = tabs.indexOf(id), rest = tabs.filter((t) => t !== id)
    if (at < 0) return
    const next = rest[Math.min(at, rest.length - 1)]
    this.#asked.delete(id)
    const left = recent.filter((r) => r !== id)
    this.#store.put({ ...now, tabs: rest, recent: next === undefined || left.includes(next) ? left : [next, ...left].slice(0, kept), marked: new Set([...marked].filter((m) => m !== id)), screen: screen.at !== 'file' || screen.id !== id ? screen : next === undefined ? now.cameFrom : { at: 'file', id: next } })
    this.#connection?.leave(id)
  }
  readonly signIn = (token: string): void => { this.#token = token; this.#connection?.signedInAgain() }
  readonly renew = (): void => { this.#connection?.renew() }
  readonly show = (screen: Screen): void => {
    if (screen.at === 'file') { this.open(screen.id); return }
    const now = this.#store.view()
    if (!isSame(now.screen, screen)) this.#store.put({ ...now, screen })
  }
  readonly mark = (id: string): void => {
    const now = this.#store.view()
    if (!now.tabs.includes(id) || now.marked.has(id) || (now.screen.at === 'file' && now.screen.id === id)) return
    this.#store.put({ ...now, marked: new Set([...now.marked, id]) })
  }
  readonly takePlace = (id: string): string | undefined => { const place = this.#asked.get(id); this.#asked.delete(id); return place }
  readonly placed = (id: string, place: string): void => { this.places.put({ ...this.places.view(), [id]: place }) }
  readonly selection = (): Selection | undefined => {
    const { screen } = this.#store.view(), place = screen.at === 'file' ? this.places.view()[screen.id] : undefined, revision = screen.at === 'file' ? this.#connection?.revisionOf(screen.id) : undefined
    return screen.at !== 'file' || place === undefined || revision === undefined ? undefined : { file: screen.id, place, revision }
  }

  readonly join = (make: (office: Office) => Connection): Connection => {
    this.#connection ??= make(this)
    this.#joined?.()
    return this.#connection
  }
  readonly rest = (): void => { this.#connection?.rest() }
  readonly wake = (): (() => void) => { this.#connection?.wake(); this.#joined = () => { this.#connection?.wake() }; return () => { this.#joined = undefined; this.rest() } }
}
