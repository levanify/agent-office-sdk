import type { FileHost, PersonHere } from '@office/core'
import type { Lifetime, Stop } from './lifetime.ts'

const long = 3_000
interface Seen { readonly doing: string; readonly stop: Stop }

export class NamesShown {
  readonly #seen = new Map<string, Seen>()
  readonly #shown = new Set<string>()
  readonly has = ({ connection }: PersonHere): boolean => this.#shown.has(connection)
  readonly begin = (lifetime: Lifetime, host: FileHost<unknown>, paint: () => void): void => {
    const look = (): void => {
      const { people, held, me } = host.view(), others = people.filter((p) => p.connection !== me?.connection && p.place !== undefined), writing = new Set([...held.values()].map((p) => p.connection))
      for (const [connection, { stop }] of this.#seen) if (!others.some((p) => p.connection === connection)) { stop(); this.#seen.delete(connection); this.#shown.delete(connection) }
      for (const { connection, place } of others) {
        const doing = `${writing.has(connection) ? 'writes' : 'is'} ${place ?? ''}`, before = this.#seen.get(connection)
        if (before?.doing === doing) continue
        before?.stop()
        this.#shown.add(connection)
        this.#seen.set(connection, { doing, stop: lifetime.after(long, () => { this.#shown.delete(connection); paint() }) })
      }
    }
    this.#seen.clear()
    this.#shown.clear()
    lifetime.follow(host.subscribe, look)
    look()
  }
}
