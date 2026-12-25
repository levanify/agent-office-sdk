import { plan } from '../store/plan.ts'
import { ending, type Held } from '../store/together/ending.ts'
import type { Database, OutsideList, Taken, Transaction } from '../store/together/transaction.ts'
import { letterFor } from './letters.ts'
import { days, isOver, locksAt, nextStep, type Ended } from './next-step.ts'
import type { Payment, Plan, PlanOptions } from './plans.ts'

export interface Looks {
  readonly database: Database
  readonly options: PlanOptions | undefined
  readonly outside: OutsideList | undefined
  readonly origin: string
  readonly now: () => Date
  readonly after: (milliseconds: number, run: () => void) => () => void
  readonly addressesOf: (organisation: string, people: readonly string[]) => Promise<readonly string[]>
  readonly removeFiles: (organisation: string) => Promise<void>
  readonly accessChanged: (organisation: string) => void
}
export class NoAnswer extends Error {}
const day = 86_400_000
const orUndefined = <T>(value: T | null): T | undefined => value ?? undefined

export class Looking {
  readonly kinds: readonly string[] = ['look at the organisation']
  readonly #its: Looks
  constructor(its: Looks) {
    this.#its = its
  }

  ask(organisation: string): Promise<void> {
    return this.#its.database.atTheDoor(async (tx) => {
      await tx.tell(ending.askToLook, { organisation })
    })
  }
  async closeAgain(): Promise<void> {
    for (const { what, organisation, at } of (await this.#its.outside?.lastOfEach()) ?? []) {
      if (what !== 'back')
        await this.#its.database.atTheDoor((tx) =>
          tx.tell(ending.closeAgain, {
            organisation,
            why: what === 'deleted' ? 'deleting' : 'moved',
            at: new Date(at),
          }),
        )
    }
  }
  readonly carryOut = async (taken: Taken): Promise<void> => {
    const { database, removeFiles, accessChanged } = this.#its,
      { organisation_id: organisation } = taken
    const found = await database.onWith(taken, (tx) => this.#look(tx, organisation))
    if (found === 'changed') accessChanged(organisation)
    if (found !== 'goes') return
    await removeFiles(organisation)
    await database.onWith(taken, (tx) => tx.tell(ending.deleteRows, {}))
  }
  async #look(tx: Transaction, organisation: string): Promise<'the same' | 'changed' | 'goes'> {
    const held = await tx.one(ending.hold, {}),
      { options, now } = this.#its
    if (held === undefined || held.closed_for === 'copying' || held.closed_for === 'arriving') return 'the same'
    if (held.closed_for === 'deleting') return 'goes'
    if (held.closed_for === 'asked' || held.closed_for === 'moved')
      return this.#afterItWasClosed(tx, organisation, held)
    const payment = options?.payment
    if (payment === undefined || held.plan === null) return 'the same'
    const paid = await this.#planOf(payment, organisation)
    if (paid !== undefined) return this.#goesOn(tx, organisation, held, paid)
    if (held.closed_at !== null) return isOver(held.closed_at, now()) ? this.#goes(tx) : 'the same'
    if (held.ends_at === null) {
      await tx.tell(ending.endPlan, { at: now() })
      return 'the same'
    }
    const ended: Ended = {
      endsAt: held.ends_at,
      firstLetterAt: orUndefined(held.first_letter_at),
      lastLetterAt: orUndefined(held.last_letter_at),
    }
    switch (nextStep(ended, now())) {
      case 'nothing':
        return 'the same'
      case 'first letter':
        return this.#write(tx, organisation, held, 'first', ended)
      case 'last letter':
        return this.#write(tx, organisation, held, 'last', ended)
      case 'lock':
        return this.#lock(tx, organisation, held, payment)
    }
  }
  async #afterItWasClosed(
    tx: Transaction,
    organisation: string,
    { closed_at: closedAt }: Held,
  ): Promise<'the same' | 'goes'> {
    const payment = this.#its.options?.payment
    if (payment !== undefined) {
      await this.#answerOf((signal) => payment.close(organisation, signal))
      if ((await this.#planOf(payment, organisation)) !== undefined)
        throw new Error(`The payment company still has a plan for ${organisation}, which is closed`)
    }
    return closedAt !== null && isOver(closedAt, this.#its.now()) ? this.#goes(tx) : 'the same'
  }
  async #goesOn(
    tx: Transaction,
    organisation: string,
    held: Held,
    { name, files, agentWork, requests }: Plan,
  ): Promise<'the same' | 'changed'> {
    await tx.tell(plan.put, { organisation, name, files, agentWork, requests, waits: false, endsAt: null })
    if (held.closed_at === null) return 'the same'
    await tx.tell(ending.reopen, { organisation, at: this.#its.now() })
    return 'changed'
  }
  async #write(
    tx: Transaction,
    organisation: string,
    { name }: Held,
    which: 'first' | 'last',
    ended: Ended,
  ): Promise<'the same'> {
    const { options, origin, now, addressesOf } = this.#its,
      at = now()
    if (options?.letters === undefined) return 'the same'
    const to = await addressesOf(
      organisation,
      (await tx.all(ending.administrators, {})).map(({ id }) => id),
    )
    if (to.length === 0) return 'the same'
    const locks = locksAt(which === 'first' ? { ...ended, firstLetterAt: at } : { ...ended, lastLetterAt: at })
    await options.letters(
      letterFor(which, { organisation, name, to, origin, locks, goes: new Date(locks.getTime() + days.locked * day) }),
    )
    await tx.tell(ending.noteLetter, { which, at })
    return 'the same'
  }
  async #lock(tx: Transaction, organisation: string, held: Held, payment: Payment): Promise<'the same' | 'changed'> {
    await this.#answerOf((signal) => payment.close(organisation, signal))
    const paid = await this.#planOf(payment, organisation)
    if (paid !== undefined) return this.#goesOn(tx, organisation, held, paid)
    await tx.tell(ending.close, { why: 'ended', at: this.#its.now() })
    return 'changed'
  }
  async #goes(tx: Transaction): Promise<'goes'> {
    await tx.tell(ending.beginDeleting, { at: this.#its.now() })
    return 'goes'
  }
  #planOf(payment: Payment, organisation: string): Promise<Plan | undefined> {
    return this.#answerOf((signal) => payment.planOf(organisation, signal))
  }
  async #answerOf<T>(ask: (signal: AbortSignal) => Promise<T>): Promise<T> {
    const { options, after } = this.#its,
      seconds = options?.secondsForAnAnswer ?? 10,
      limit = new AbortController(),
      late = Promise.withResolvers<never>()
    const stop = after(seconds * 1_000, () => {
      const why = new Error(`Nothing came within ${seconds} seconds`)
      limit.abort(why)
      late.reject(why)
    })
    try {
      return await Promise.race([ask(limit.signal), late.promise])
    } catch (error) {
      throw new NoAnswer('The payment company did not answer', { cause: error })
    } finally {
      stop()
    }
  }
}
