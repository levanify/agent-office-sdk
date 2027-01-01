import { Effect } from 'effect'
import type { Extension } from './library.ts'
import type { Connection, TakenBack } from './connection.ts'
import { Failure } from './failure.ts'
import { promised, type Work } from './page-runner.ts'
import type { PublishedConnection } from './published-connection.ts'
import type { OpenStore } from './recovery-policy.ts'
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
export interface OfficeView {
  readonly tabs: readonly string[]
  readonly screen: Screen
  readonly marked: ReadonlySet<string>
  readonly recent: readonly string[]
  readonly cameFrom: Screen
}
export interface Selection {
  readonly file: string
  readonly place: string
  readonly revision: number
}
export interface OfficeSettings {
  readonly openStore?: OpenStore | undefined
  readonly server: string
  readonly token?: string | undefined
  readonly signIn?: (() => Promise<string>) | undefined
}

const kept = 4,
  nothingOpen = (): OfficeView => ({
    tabs: [],
    screen: { at: 'files' },
    marked: new Set(),
    recent: [],
    cameFrom: { at: 'files' },
  }),
  lists: ReadonlySet<Screen['at']> = new Set(['files', 'search', 'bin', 'shared'])
const everything = 'everything from this request',
  notMounted = (): Failure => new Failure({ reason: 'not_ready', message: 'The workspace is not on this page yet' })
const isSame = (a: Screen, b: Screen): boolean => JSON.stringify(a) === JSON.stringify(b)

export class Office {
  readonly settings: OfficeSettings
  readonly #store = new Store<OfficeView>(nothingOpen())
  readonly #asked = new Map<string, string>()
  readonly places = new Store<Readonly<Record<string, string>>>({})
  #token: string | undefined
  #standard: Connection | undefined
  #publish: (() => PublishedConnection) | undefined
  #published: PublishedConnection | undefined
  #extended: Connection<Extension> | undefined
  get #connected() {
    return this.#standard ?? this.#extended
  }
  get #connection() {
    return this.#connected ?? this.#published
  }
  #joined: (() => void) | undefined
  constructor(settings: OfficeSettings) {
    this.settings = settings
    this.#token = settings.token
  }
  readonly view = (): OfficeView => this.#store.view()
  get subscribe(): Store<OfficeView>['subscribe'] {
    return this.#store.subscribe
  }
  readonly token = (): string | undefined => this.#token

  readonly open = (id: string, place?: string): void => {
    const { tabs, marked, recent, screen, cameFrom } = this.#store.view()
    if (place !== undefined) this.#asked.set(id, place)
    this.#leaveShown(id)
    this.#store.put({
      tabs: tabs.includes(id) ? tabs : [...tabs, id],
      screen: { at: 'file', id },
      recent: this.#mounted([id, ...recent.filter((r) => r !== id)]),
      marked: new Set([...marked].filter((m) => m !== id)),
      cameFrom: lists.has(screen.at) ? screen : cameFrom,
    })
    this.#connection?.arrive(id)
  }
  readonly offer = (id: string, place?: string): void => {
    const now = this.#store.view()
    if (now.screen.at !== 'file') {
      this.open(id, place)
      return
    }
    if (now.screen.id === id) return
    if (place !== undefined) this.#asked.set(id, place)
    this.#store.put({
      ...now,
      tabs: now.tabs.includes(id) ? now.tabs : [...now.tabs, id],
      marked: new Set([...now.marked, id]),
    })
    this.#connection?.offered(id)
  }
  static openSheetInside(office: Office, parent: string, id: string, place: string): Work<boolean> {
    const connection = office.#connected
    if (connection === undefined || parent === id) return Effect.succeed(false)
    return Effect.map(connection.calls.act('fetch', { id, what: 'outline', limit: 1 }), (about) => {
      const { screen } = office.view()
      if (
        about.type !== 'spreadsheet' ||
        connection !== office.#connected ||
        screen.at !== 'file' ||
        screen.id !== parent
      )
        return false
      office.offer(id, place)
      connection.arrive(id)
      return true
    })
  }
  readonly takeBack = (request: string): Promise<TakenBack> => {
    const connection = this.#connected
    return connection === undefined
      ? (this.#published?.takeBack([request], everything) ?? promised(Effect.fail(notMounted())))
      : promised(connection.takeBack([request], everything))
  }
  readonly close = (id: string): void => {
    if (this.#connection === undefined) this.drop(id)
    else this.#connection.leave(id)
  }
  readonly drop = (id: string): void => {
    const now = this.#store.view(),
      { tabs, screen, marked, recent } = now,
      at = tabs.indexOf(id),
      rest = tabs.filter((t) => t !== id)
    if (at < 0) return
    const next = rest[Math.min(at, rest.length - 1)]
    this.#asked.delete(id)
    const left = recent.filter((r) => r !== id)
    this.#store.put({
      ...now,
      tabs: rest,
      recent: next === undefined || left.includes(next) ? left : this.#mounted([next, ...left]),
      marked: new Set([...marked].filter((m) => m !== id)),
      screen:
        screen.at !== 'file' || screen.id !== id
          ? screen
          : next === undefined
            ? now.cameFrom
            : { at: 'file', id: next },
    })
    this.unplaced(id)
    if (next !== undefined && screen.at === 'file' && screen.id === id) this.#connection?.arrive(next)
  }
  readonly clear = (): void => {
    this.#asked.clear()
    this.places.put({})
    this.#store.put(nothingOpen())
  }
  #mounted(recent: readonly string[]): readonly string[] {
    return recent.filter((id, at) => at < kept || this.#connection?.isUnsaved(id) === true)
  }
  #leaveShown(next?: string): void {
    const { screen } = this.#store.view()
    if (screen.at === 'file' && screen.id !== next) this.#connection?.handOver(screen.id)
  }
  readonly signIn = (token: string): void => {
    this.#token = token
    this.#connection?.signedInAgain()
  }
  readonly renew = (): void => {
    this.#connection?.renew()
  }
  readonly show = (screen: Screen): void => {
    if (screen.at === 'file') {
      this.open(screen.id)
      return
    }
    const now = this.#store.view()
    if (isSame(now.screen, screen)) return
    this.#leaveShown()
    this.#store.put({ ...this.#store.view(), screen })
  }
  readonly mark = (id: string): void => {
    const now = this.#store.view()
    if (!now.tabs.includes(id) || now.marked.has(id) || (now.screen.at === 'file' && now.screen.id === id)) return
    this.#store.put({ ...now, marked: new Set([...now.marked, id]) })
  }
  readonly takePlace = (id: string): string | undefined => {
    const place = this.#asked.get(id)
    this.#asked.delete(id)
    return place
  }
  readonly placed = (id: string, place: string): void => {
    this.places.put({ ...this.places.view(), [id]: place })
  }
  readonly unplaced = (id: string): void => {
    this.places.put(Object.fromEntries(Object.entries(this.places.view()).filter(([of]) => of !== id)))
  }
  readonly selection = (): Selection | undefined => {
    const { screen } = this.#store.view(),
      place = screen.at === 'file' ? this.places.view()[screen.id] : undefined,
      revision = screen.at === 'file' ? this.#connection?.revisionOf(screen.id) : undefined
    return screen.at !== 'file' || place === undefined || revision === undefined
      ? undefined
      : { file: screen.id, place, revision }
  }

  readonly displayedPlace = () => {
    const selected = this.selection()
    if (selected === undefined) return undefined
    const { file, place } = selected
    const current = this.#connection?.file(file).view()
    return current?.state === 'open' ? { file, place, version: current.opened.host.view().version } : undefined
  }

  readonly join = (make: (office: Office) => PublishedConnection): PublishedConnection => {
    if (this.#extended !== undefined) throw new Error('Mount separate Office providers for different editors')
    this.#published ??= this.#publish === undefined ? make(this) : this.#publish()
    this.#joined?.()
    return this.#published
  }
  static connected(
    office: Office,
    make: (office: Office) => Connection,
    published: (connection: Connection) => PublishedConnection,
  ): Connection {
    if (office.#extended !== undefined) throw new Error('Mount separate Office providers for different editors')
    if (office.#standard === undefined) {
      const standard = make(office)
      office.#standard = standard
      office.#publish = () => published(standard)
      office.#published = undefined
    }
    office.#joined?.()
    return office.#standard
  }
  static withExtensions(office: Office, make: (office: Office) => Connection<Extension>) {
    if (office.#standard !== undefined) throw new Error('Mount separate Office providers for different editors')
    office.#extended ??= make(office)
    office.#joined?.()
    return office.#extended
  }
  readonly rest = (): void => {
    this.#connection?.rest()
  }
  readonly wake = (): (() => void) => {
    this.#connection?.wake()
    this.#joined = () => {
      this.#connection?.wake()
    }
    return () => {
      this.#joined = undefined
      this.rest()
    }
  }
}
export function wantedFile({ settings, view }: Office): string | undefined {
  const { screen } = view()
  return settings.signIn !== undefined
    ? undefined
    : screen.at === 'file'
      ? screen.id
      : screen.at === 'review'
        ? screen.file
        : undefined
}
