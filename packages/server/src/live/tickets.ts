import { freshKey, printOf } from '../store/together/transaction.ts'

const lasts = 60_000
export class Tickets {
  readonly #open = new Map<string, { readonly key: string; readonly ends: number }>()
  give(key: string, now: number): string {
    for (const [print, its] of this.#open) if (its.ends < now) this.#open.delete(print)
    const ticket = freshKey('lt')
    this.#open.set(printOf(ticket), { key, ends: now + lasts })
    return ticket
  }
  take(ticket: string, now: number): string | undefined {
    const print = printOf(ticket), its = this.#open.get(print)
    this.#open.delete(print)
    return its === undefined || its.ends < now ? undefined : its.key
  }
}
