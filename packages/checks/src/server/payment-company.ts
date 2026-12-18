import type { Payment, Plan } from '@office/server'

export interface Asked { readonly reached: Promise<void>; readonly answer: () => void }
export class PaymentCompany implements Payment {
  readonly #plans = new Map<string, Plan>()
  #silent = false
  #slow: { readonly reached: () => void; readonly until: Promise<void> } | undefined
  #closed: readonly string[] = []
  #paysAfterClosing: { readonly organisation: string; readonly plan: Plan } | undefined
  get closed(): readonly string[] { return this.#closed }
  isPaidRightAfterClosing(organisation: string, plan: Plan): void { this.#paysAfterClosing = { organisation, plan } }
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
    this.#closed = [...this.#closed, organisation]
    this.#plans.delete(organisation)
    if (this.#paysAfterClosing?.organisation === organisation) { this.sells(organisation, this.#paysAfterClosing.plan); this.#paysAfterClosing = undefined }
    return Promise.resolve()
  }
}
