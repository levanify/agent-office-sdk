import type { LivePerson } from './live-person.ts'

const most = 2
export class Typist {
  readonly #types: LivePerson
  readonly #watches: LivePerson
  #turn = 0
  private constructor(types: LivePerson, watches: LivePerson) {
    this.#types = types
    this.#watches = watches
  }
  static async in(types: LivePerson, watches: LivePerson): Promise<Typist> {
    await Promise.all([types.next('welcome'), watches.next('welcome')])
    return new Typist(types, watches)
  }
  async placesOf(changeId: string): Promise<readonly string[]> {
    const told = await this.#watches.untilHeard((heard) =>
      heard.find((m) => m.kind === 'closed' || (m.kind === 'changed' && m.change.id === changeId)),
    )
    if (told.kind !== 'changed') return []
    return [
      ...new Set(
        told.change.recorded.touched.flatMap((t) =>
          'writes' in t && (t.what === 'content' || t.what === 'existence') ? [t.writes] : [],
        ),
      ),
    ].slice(0, most)
  }
  async holds(place: string): Promise<() => Promise<void>> {
    const turn = ++this.#turn
    this.#types.say({ kind: 'hold', turn, place })
    const reply = await this.#types.untilHeard((heard) =>
      heard.filter((m) => m.kind === 'held' || m.kind === 'refused').find((m) => m.turn === turn),
    )
    if (reply.kind === 'refused') throw new Error(`Nobody can type in ${place}`)
    return async () => {
      const before = this.#timesFree(place)
      this.#types.say({ kind: 'release', turn })
      await this.#watches.untilHeard(() => (this.#timesFree(place) > before ? true : undefined))
    }
  }
  leave(): void {
    this.#types.leave()
    this.#watches.leave()
  }
  #timesFree(place: string): number {
    return this.#watches.heard.filter((m) => m.kind === 'holding' && m.place === place && m.by === undefined).length
  }
}
