import type { Attempt, Draft, Drafting, NotTaken, RawEdit } from '@office/core'
import { drafting, holdsPlace, isUnfinished, type Drafted, type DraftedEvent } from '../states/drafting.ts'

export interface DraftsHost {
  readonly revision: () => number
  readonly hold: (place: string) => void
  readonly letGo: (place: string) => void
  readonly send: (edits: readonly RawEdit[], says: string, since: number) => string | Attempt
  readonly changed: () => void
}
export interface Kept {
  readonly place: string
  readonly text: string
  readonly message: string | undefined
}
interface One {
  readonly begun: Drafting
}

export class Drafts {
  readonly #host: DraftsHost
  readonly #open = new Map<One, Drafted>()
  #leaving: One | undefined
  constructor(host: DraftsHost) {
    this.#host = host
  }
  get unfinished(): number {
    return [...this.#open].filter(([one, now]) => one !== this.#leaving && isUnfinished(now)).length
  }
  get kept(): readonly Kept[] {
    return this.#keptOf([...this.#open])
  }

  readonly begin = (begun: Drafting): Draft => {
    const one: One = { begun },
      isFirst = !this.#isHeld(begun.place)
    let since = this.#host.revision()
    this.#open.set(one, drafting.start({ was: begun.was }))
    if (isFirst) this.#host.hold(begun.place)
    return {
      typed: (text) => {
        this.#step(one, { kind: 'typed', text })
      },
      fitted: () => {
        since = this.#host.revision()
      },
      cancel: () => {
        this.#step(one, { kind: 'cancelled' })
      },
      send: (edits, says) => {
        const { doing } = this.#open.get(one) ?? { doing: 'ended' }
        if (doing === 'sent' || doing === 'ended') return undefined
        this.#leaving = one
        const sent = this.#host.send(edits, says, since)
        this.#leaving = undefined
        this.#step(
          one,
          typeof sent === 'string'
            ? { kind: 'sent', change: sent }
            : { kind: 'refused', message: sent.refusal.message },
        )
        return typeof sent === 'string' ? undefined : sent
      },
    }
  }
  readonly finish = (): void => {
    for (const [{ begun }, now] of this.#open) if (now.doing === 'typing' && isUnfinished(now)) begun.finish()
  }
  readonly giveBack = (): readonly Kept[] => {
    const left = [...this.#open].filter(([, now]) => now.doing !== 'sent'),
      words = this.#keptOf(left)
    for (const [one] of left) this.#step(one, { kind: 'cancelled' })
    return words
  }
  readonly heldBy = (place: string, why: NotTaken): void => {
    for (const [one, now] of this.#open) if (one.begun.place === place && now.doing === 'typing') this.#refuse(one, why)
  }
  readonly refused = (change: string, why: NotTaken): boolean => {
    const one = this.#sentAs(change)
    if (one !== undefined) this.#refuse(one, why)
    return one !== undefined
  }
  readonly owns = (change: string): boolean => this.#sentAs(change) !== undefined
  readonly saved = (change: string): void => {
    const one = this.#sentAs(change)
    if (one === undefined) return
    this.#step(one, { kind: 'saved' })
    one.begun.saved?.()
  }

  #keptOf(some: readonly (readonly [One, Drafted])[]): readonly Kept[] {
    return some.flatMap(
      ([
        {
          begun: { place },
        },
        now,
      ]) =>
        now.doing === 'ended' || now.text === now.was
          ? []
          : [{ place, text: now.text, message: now.doing === 'refused' ? now.message : undefined }],
    )
  }
  #refuse(one: One, why: NotTaken): void {
    this.#step(one, { kind: 'refused', message: why.message })
    one.begun.refused(why)
  }
  #sentAs(change: string): One | undefined {
    return [...this.#open].find(([, now]) => now.doing === 'sent' && now.change === change)?.[0]
  }
  #isHeld(place: string): boolean {
    return [...this.#open].some(([one, now]) => one.begun.place === place && holdsPlace(now))
  }
  #step(one: One, event: DraftedEvent): void {
    const before = this.#open.get(one),
      { place } = one.begun,
      wasHeld = this.#isHeld(place)
    if (before === undefined) return
    const now = drafting.step(before, event)
    if (now === before) return
    if (now.doing === 'ended') this.#open.delete(one)
    else this.#open.set(one, now)
    if (wasHeld && !this.#isHeld(place)) this.#host.letGo(place)
    if (isUnfinished(before) !== isUnfinished(now) || before.doing !== now.doing) this.#host.changed()
  }
}
