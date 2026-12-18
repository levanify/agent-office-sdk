import type { FromBrowser, PersonHere } from '@office/core'

const firstTurn = 1_000_000_000
interface Asked { readonly place: string; readonly turn: number; readonly answer: ((holder: PersonHere | undefined) => void) | undefined }

export class Holds {
  readonly #send: (message: FromBrowser) => void
  readonly #online: () => boolean
  readonly #tell: (message: string) => void
  #turn = firstTurn
  #mine: Asked | undefined
  #others: ReadonlyMap<string, PersonHere> = new Map()
  constructor(send: (message: FromBrowser) => void, online: () => boolean, tell: (message: string) => void) { this.#send = send; this.#online = online; this.#tell = tell }
  get others(): ReadonlyMap<string, PersonHere> { return this.#others }
  get unanswered(): boolean { return this.#mine?.answer !== undefined }

  hold(place: string): Promise<PersonHere | undefined> {
    this.#mine?.answer?.(undefined)
    const turn = ++this.#turn
    if (!this.#online()) { this.#mine = { place, turn, answer: undefined }; return Promise.resolve(undefined) }
    return new Promise((answer) => {
      this.#mine = { place, turn, answer }
      this.#send({ kind: 'hold', turn, place })
    })
  }
  release(): void {
    const mine = this.#mine
    if (mine === undefined) return
    this.#mine = undefined
    mine.answer?.(undefined)
    this.#send({ kind: 'release', turn: mine.turn })
  }
  granted(turn: number): void {
    const mine = this.#mine
    if (mine?.turn !== turn) return
    this.#mine = { ...mine, answer: undefined }
    mine.answer?.(undefined)
  }
  refused(turn: number, by: PersonHere, message: string): boolean {
    if (turn < firstTurn) return false
    const mine = this.#mine
    if (mine?.turn !== turn) return true
    this.#mine = undefined
    if (mine.answer === undefined) this.#tell(message)
    mine.answer?.(by)
    return true
  }
  holding(place: string, by: PersonHere | undefined): void {
    const next = new Map(this.#others)
    if (by === undefined) next.delete(place); else next.set(place, by)
    this.#others = next
  }
  lineLost(): void {
    this.#others = new Map()
    const mine = this.#mine
    if (mine?.answer === undefined) return
    this.#mine = { ...mine, answer: undefined }
    mine.answer(undefined)
  }
  lineBack(): void {
    if (this.#mine !== undefined) this.#send({ kind: 'hold', turn: this.#mine.turn, place: this.#mine.place })
  }
}
