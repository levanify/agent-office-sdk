import { Effect, Schema } from 'effect'
import type { FileHost } from '@office/core'
import type { Link } from '../../model/margin.ts'
import { inFileOrder, type PlaceInFile, type PlaceSaid } from './place-said.ts'
import type { Lifetime } from './lifetime.ts'
import { asked, beginWith, type Asked } from './page-runner.ts'

export type LinkState = Link['state'] | 'not_visible_to_you'
export interface SeenLink extends Omit<Link, 'state'>, PlaceSaid {
  readonly state: LinkState
  readonly place: string | undefined
  readonly file: string | undefined
}
interface Found {
  readonly state: LinkState
  readonly file: string | undefined
}
interface WithLinks {
  readonly margin: { readonly links: readonly Link[] }
  readonly addressOf: (anchor: Link['at']) => string | undefined
}

type Asks = Pick<FileHost<WithLinks>, 'view' | 'subscribe' | 'ask'>
type ShownPage = Pick<Document, 'visibilityState' | 'addEventListener' | 'removeEventListener'>

const Traced = Schema.Struct({
  revision: Schema.Finite,
  sources: Schema.optional(
    Schema.Array(
      Schema.Struct({
        place: Schema.String,
        id: Schema.optional(Schema.String),
        link: Schema.optional(Schema.String),
        from: Schema.String,
        value: Schema.optional(Schema.String),
        lastKnown: Schema.optional(Schema.String),
        state: Schema.Literals(['current', 'changed', 'gone', 'not_visible_to_you', 'not_checked_yet']),
      }),
    ),
  ),
  next: Schema.optional(Schema.String),
})
type Step = NonNullable<(typeof Traced.Type)['sources']>[number]
const keyOf = ({ id, artifact, address, shown, mark, revision }: Link): string =>
  JSON.stringify([id, artifact, address, shown, revision, mark])
const between = 15_000,
  soon = 1_500
const isOf =
  ({ id, artifact, shown, feeds }: Link) =>
  (step: Step): boolean =>
    step.link === id &&
    (step.id === undefined || step.id === artifact) &&
    (feeds !== undefined || (step.value ?? step.lastKnown ?? '') === shown)
const before = ' in "',
  titleIn = (from: string): string => from.slice(from.indexOf(before) + before.length, -1)
const foundFor = (step: Step | undefined): Found => ({
  state: step?.state ?? 'not_checked_yet',
  file: step?.id === undefined ? undefined : titleIn(step.from),
})

export class LinkStates {
  readonly #host: Asks
  readonly #changed: () => void
  readonly #placeOf: (at: Link['at']) => PlaceInFile | undefined
  #states: ReadonlyMap<string, Found> | undefined
  #seen:
    | {
        readonly version: number
        readonly states: ReadonlyMap<string, Found> | undefined
        readonly links: readonly SeenLink[]
      }
    | undefined
  #asking = false
  #again = false
  #unsaved = false
  constructor(host: Asks, placeOf: (at: Link['at']) => PlaceInFile | undefined, changed: () => void) {
    this.#host = host
    this.#placeOf = placeOf
    this.#changed = changed
  }
  get all(): readonly SeenLink[] {
    const {
        version,
        reader: { margin, addressOf },
      } = this.#host.view(),
      states = this.#states,
      known = this.#seen
    if (known?.version === version && known.states === states) return known.links
    const links = inFileOrder(margin.links, this.#placeOf).map((link) => ({
      ...link,
      place: addressOf(link.at),
      file: undefined,
      state: link.state === 'current' ? ('not_checked_yet' as const) : link.state,
      ...states?.get(keyOf(link)),
    }))
    this.#seen = { version, states, links }
    return links
  }
  begin(lifetime: Lifetime, page: ShownPage): void {
    let known: readonly Link[] = [],
      waits = false,
      { connected } = this.#host.view()
    const ask = (): void => {
      if (page.visibilityState === 'visible') this.#ask(lifetime)
    }
    const look = (): void => {
      const {
          reader: {
            margin: { links },
          },
          connected: now,
          waiting,
        } = this.#host.view(),
        isBack = now && !connected,
        isSaved = this.#unsaved && waiting === 0
      connected = now
      if (isBack || isSaved) ask()
      if (links === known || waits) return
      waits = true
      lifetime.after(soon, () => {
        waits = false
        known = this.#host.view().reader.margin.links
        ask()
      })
    }
    lifetime.follow(this.#host.subscribe, look)
    lifetime.listen<DocumentEventMap, 'visibilitychange'>(page, 'visibilitychange', ask)
    lifetime.every(between, ask)
    ask()
    known = this.#host.view().reader.margin.links
  }
  #ask(lifetime: Lifetime): void {
    const {
      id,
      reader: {
        margin: { links },
      },
      connected,
      waiting,
      revision,
    } = this.#host.view()
    if (links.length === 0 || !connected) return
    this.#unsaved = waiting > 0
    if (this.#unsaved) return
    if (this.#asking) {
      this.#again = true
      return
    }
    this.#asking = true
    const done = (steps: readonly Step[] | undefined): void => {
      this.#asking = false
      if (!lifetime.open) return
      if (steps !== undefined) {
        this.#take(steps, new Set(links.map(keyOf)))
        this.#changed()
      }
      if (this.#again) {
        this.#again = false
        this.#ask(lifetime)
      }
    }
    const report = (): void => {
      done(undefined)
    }
    beginWith(this.#read(id, revision), done, report)
  }
  #take(steps: readonly Step[], asked: ReadonlySet<string>): void {
    const { margin } = this.#host.view().reader
    this.#states = new Map(
      margin.links.filter((l) => asked.has(keyOf(l))).map((l) => [keyOf(l), foundFor(steps.find(isOf(l)))]),
    )
  }
  #read(id: string, least: number): Asked<readonly Step[] | undefined> {
    return Effect.gen({ self: this }, function* () {
      const steps: Step[] = []
      let after: string | undefined
      do {
        const {
          sources = [],
          next,
          revision,
        } = yield* asked(() =>
          this.#host.ask(
            'fetch',
            { id, what: 'trace', only: 'linked', limit: 500, ...(after === undefined ? {} : { after }) },
            Traced,
          ),
        )
        if (revision < least) return undefined
        steps.push(...sources)
        after = next
      } while (after !== undefined)
      return steps
    })
  }
}
