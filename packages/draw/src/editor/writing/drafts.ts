import type { Attempt, Draft, Drafting, NotTaken, RawEdit } from '@office/core'
import { drafted, holdsPlace, isUnfinished, type Drafted, type DraftedEvent } from '../states/drafting.ts'

export interface DraftsHost {
  readonly revision: () => number
  readonly hold: (place: string) => void
  readonly letGo: (place: string) => void
  readonly send: (edits: readonly RawEdit[], says: string, since: number) => string | Attempt
  readonly changed: () => void
}
export interface Kept { readonly place: string; readonly text: string; readonly message: string | undefined }
interface Open { readonly drafting: Drafting; now: Drafted }

export class Drafts {
  readonly #host: DraftsHost
  readonly #open = new Set<Open>()
  #leaving: Open | undefined
  constructor(host: DraftsHost) { this.#host = host }
  get unfinished(): number { return [...this.#open].filter((one) => one !== this.#leaving && isUnfinished(one.now)).length }
  get kept(): readonly Kept[] { return [...this.#open].flatMap(({ drafting: { place }, now }) => (now.doing === 'ended' || now.text === now.was ? [] : [{ place, text: now.text, message: now.doing === 'refused' ? now.message : undefined }])) }

  readonly begin = (drafting: Drafting): Draft => {
    const one: Open = { drafting, now: drafted.start({ was: drafting.was }) }, { place } = drafting, isFirst = !this.#isHeld(place)
    let since = this.#host.revision()
    this.#open.add(one)
    if (isFirst) this.#host.hold(place)
    return {
      typed: (text) => { this.#step(one, { kind: 'typed', text }) },
      fitted: () => { since = this.#host.revision() },
      cancel: () => { this.#step(one, { kind: 'cancelled' }) },
      send: (edits, says) => {
        if (one.now.doing === 'sent' || one.now.doing === 'ended') return undefined
        this.#leaving = one
        const sent = this.#host.send(edits, says, since)
        this.#leaving = undefined
        this.#step(one, typeof sent === 'string' ? { kind: 'sent', change: sent } : { kind: 'refused', message: sent.refusal.message })
        return typeof sent === 'string' ? undefined : sent
      },
    }
  }
  readonly finish = (): void => { for (const one of [...this.#open]) if (one.now.doing === 'typing' && isUnfinished(one.now)) one.drafting.finish() }
  readonly heldBy = (place: string, why: NotTaken): void => { for (const one of [...this.#open]) if (one.drafting.place === place && one.now.doing === 'typing') this.#refuse(one, why) }
  readonly refused = (change: string, why: NotTaken): boolean => {
    const one = this.#sentAs(change)
    if (one !== undefined) this.#refuse(one, why)
    return one !== undefined
  }
  readonly owns = (change: string): boolean => this.#sentAs(change) !== undefined
  readonly saved = (change: string): void => { const one = this.#sentAs(change); if (one !== undefined) this.#step(one, { kind: 'saved' }) }

  #refuse(one: Open, why: NotTaken): void { this.#step(one, { kind: 'refused', message: why.message }); one.drafting.refused(why) }
  #sentAs(change: string): Open | undefined { return [...this.#open].find(({ now }) => now.doing === 'sent' && now.change === change) }
  #isHeld(place: string): boolean { return [...this.#open].some((one) => one.drafting.place === place && holdsPlace(one.now)) }
  #step(one: Open, event: DraftedEvent): void {
    const before = one.now, { place } = one.drafting, wasHeld = this.#isHeld(place)
    one.now = drafted.step(before, event)
    if (one.now === before) return
    if (one.now.doing === 'ended') this.#open.delete(one)
    if (wasHeld && !this.#isHeld(place)) this.#host.letGo(place)
    if (isUnfinished(before) !== isUnfinished(one.now) || before.doing !== one.now.doing) this.#host.changed()
  }
}
