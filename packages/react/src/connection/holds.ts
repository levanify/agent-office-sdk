import type { FromBrowser, NotTaken, PersonHere } from '@office/core'

const firstTurn = 1_000_000_000
export interface HoldsParts {
  readonly send: (message: FromBrowser) => void
  readonly online: () => boolean
  readonly taken: (place: string, why: NotTaken) => void
}

export class Holds {
  readonly #parts: HoldsParts
  readonly #mine = new Map<string, number>()
  readonly #asked = new Set<number>()
  #turn = firstTurn
  #others: ReadonlyMap<string, PersonHere> = new Map()
  constructor(parts: HoldsParts) { this.#parts = parts }
  get others(): ReadonlyMap<string, PersonHere> { return this.#others }
  get unanswered(): boolean { return this.#asked.size > 0 }

  hold(place: string): void {
    if (this.#mine.has(place)) return
    this.#mine.set(place, ++this.#turn)
    if (this.#parts.online()) this.#ask(place, this.#turn)
  }
  letGo(place: string): void {
    const turn = this.#mine.get(place)
    if (turn === undefined) return
    this.#mine.delete(place)
    this.#asked.delete(turn)
    this.#parts.send({ kind: 'release', turn })
  }
  granted(turn: number): void { this.#asked.delete(turn) }
  refused(turn: number, why: NotTaken): boolean {
    if (turn < firstTurn) return false
    this.#asked.delete(turn)
    const [place] = [...this.#mine].find(([, its]) => its === turn) ?? []
    if (place === undefined) return true
    this.#mine.delete(place)
    if (why.reason === 'locked') this.#parts.taken(place, why)
    return true
  }
  holding(place: string, by: PersonHere | undefined): void {
    const next = new Map(this.#others)
    if (by === undefined) next.delete(place); else next.set(place, by)
    this.#others = next
  }
  lineLost(): void { this.#others = new Map(); this.#asked.clear() }
  lineBack(): void { for (const [place, turn] of this.#mine) this.#ask(place, turn) }
  #ask(place: string, turn: number): void {
    this.#asked.add(turn)
    this.#parts.send({ kind: 'hold', turn, place })
  }
}
