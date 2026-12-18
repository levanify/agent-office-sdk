import type { Payment, Plan } from '@office/server'

export interface Asked { readonly reached: Promise<void>; readonly answer: () => void }
export class PaymentCompany implements Payment {
  readonly #plans = new Map<string, Plan>()
  #silent = false
  #slow: { readonly reached: () => void; readonly until: Promise<void> } | undefined
  readonly closed: string[] = []
  whenClosed: ((organisation: string) => void) | undefined
  sells(organisation: string, plan: Plan): void { this.#plans.set(organisation, plan) }
  stops(organisation: string): void { this.#plans.delete(organisation) }
  saysNothing(is: boolean): void { this.#silent = is }
  answersSlowly(): Asked {
    const reached = Promise.withResolvers<void>(), until = Promise.withResolvers<void>()
    this.#slow = { reached: reached.resolve, until: until.promise }
    return { reached: reached.promise, answer: until.resolve }
  }
  async planOf(organisation: string): Promise<Plan | undefined> {
    const now = this.#plans.get(organisation), slow = this.#slow
    this.#slow = undefined
    if (this.#silent) return new Promise(() => undefined)
    if (slow !== undefined) { slow.reached(); await slow.until }
    return now
  }
  close(organisation: string): Promise<void> {
    if (this.#silent) return Promise.reject(new Error('The line is dead'))
    this.closed.push(organisation)
    this.#plans.delete(organisation)
    this.whenClosed?.(organisation)
    return Promise.resolve()
  }
}
