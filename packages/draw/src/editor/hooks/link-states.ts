import { z } from 'zod'
import type { FileHost } from '@office/core'
import type { Link } from '../../model/margin.ts'
import { inFileOrder, type PlaceInFile, type PlaceSaid } from './place-said.ts'
import type { Lifetime } from './lifetime.ts'

export type LinkState = Link['state'] | 'not_visible_to_you'
export interface SeenLink extends Omit<Link, 'state'>, PlaceSaid { readonly state: LinkState; readonly place: string | undefined }
interface WithLinks { readonly margin: { readonly links: readonly Link[] }; readonly addressOf: (anchor: Link['at']) => string | undefined }

const Traced = z.object({
  sources: z.array(z.object({ place: z.string(), from: z.string(), value: z.string().optional(), state: z.enum(['current', 'changed', 'gone', 'not_visible_to_you', 'not_checked_yet']) })).optional(),
  next: z.string().optional(),
})
type Step = NonNullable<z.infer<typeof Traced>['sources']>[number]
const keyOf = ({ id, mark, revision }: Link): string => `${id} ${revision} ${mark}`
const between = 15_000, soon = 1_500
const isOf = ({ place, address, shown }: { readonly place: string | undefined; readonly address: string; readonly shown: string }) => (step: Step): boolean => step.place === place && (step.value ?? '') === shown && (step.state === 'not_visible_to_you' || step.from.startsWith(`${address} in "`))

export class LinkStates {
  readonly #host: FileHost<WithLinks>
  readonly #changed: () => void
  readonly #placeOf: (at: Link['at']) => PlaceInFile | undefined
  #states: ReadonlyMap<string, LinkState> | undefined
  #seen: { readonly version: number; readonly states: ReadonlyMap<string, LinkState> | undefined; readonly links: readonly SeenLink[] } | undefined
  #asking = false
  #again = false
  constructor(host: FileHost<WithLinks>, placeOf: (at: Link['at']) => PlaceInFile | undefined, changed: () => void) { this.#host = host; this.#placeOf = placeOf; this.#changed = changed }
  get all(): readonly SeenLink[] {
    const { version, reader: { margin, addressOf } } = this.#host.view(), states = this.#states, known = this.#seen
    if (known?.version === version && known.states === states) return known.links
    const links = inFileOrder(margin.links, this.#placeOf).map((link) => ({ ...link, place: addressOf(link.at), state: states?.get(keyOf(link)) ?? (link.state === 'current' && states === undefined ? 'not_checked_yet' : link.state) }))
    this.#seen = { version, states, links }
    return links
  }
  begin(lifetime: Lifetime, page: Document): void {
    let known: readonly Link[] = [], waits = false, { connected } = this.#host.view()
    const ask = (): void => { if (page.visibilityState === 'visible') this.#ask(lifetime) }
    const look = (): void => {
      const { reader: { margin: { links } }, connected: now } = this.#host.view(), isBack = now && !connected
      connected = now
      if (isBack) ask()
      if (links === known || waits) return
      waits = true
      lifetime.after(soon, () => { waits = false; known = this.#host.view().reader.margin.links; ask() })
    }
    lifetime.follow(this.#host.subscribe, look)
    lifetime.listen<DocumentEventMap, 'visibilitychange'>(page, 'visibilitychange', ask)
    lifetime.every(between, ask)
    ask()
    known = this.#host.view().reader.margin.links
  }
  #ask(lifetime: Lifetime): void {
    const { id, reader, connected } = this.#host.view()
    if (reader.margin.links.length === 0 || !connected) return
    if (this.#asking) { this.#again = true; return }
    this.#asking = true
    const done = (steps: readonly Step[] | undefined): void => {
      this.#asking = false
      if (!lifetime.open) return
      if (steps !== undefined) { this.#take(steps); this.#changed() }
      if (this.#again) { this.#again = false; this.#ask(lifetime) }
    }
    const report = (): void => { done(undefined) }
    this.#read(id).then(done, report)
  }
  #take(steps: readonly Step[]): void {
    const { margin, addressOf } = this.#host.view().reader
    this.#states = new Map(margin.links.map((l) => [keyOf(l), steps.find(isOf({ place: addressOf(l.at), address: l.address, shown: l.shown }))?.state ?? 'not_checked_yet']))
  }
  async #read(id: string): Promise<readonly Step[]> {
    const steps: Step[] = []
    let after: string | undefined
    do {
      const { sources = [], next } = await this.#host.ask('fetch', { id, what: 'trace', only: 'linked', limit: 500, ...(after === undefined ? {} : { after }) }, Traced)
      steps.push(...sources)
      after = next
    } while (after !== undefined)
    return steps
  }
}
