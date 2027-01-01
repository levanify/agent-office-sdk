import { Cause, DateTime, Effect, Schema } from 'effect'
import type { AccessFailure } from '@agent-access/client/effect'
import { wordsOf, type DatabaseTrouble } from '../store/db/trouble.ts'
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
  readonly addressesOf: (
    organisation: string,
    people: readonly string[],
  ) => Effect.Effect<readonly string[], LookTrouble>
  readonly removeFiles: (organisation: string) => Effect.Effect<void, LookTrouble>
  readonly accessChanged: (organisation: string) => void
}
export class NoAnswer extends Schema.TaggedError<NoAnswer, { readonly brand: unique symbol }>()('NoAnswer', {
  message: Schema.String,
  cause: Schema.optional(Schema.Defect()),
}) {}
export class LetterNotSent extends Schema.TaggedError<LetterNotSent, { readonly brand: unique symbol }>()(
  'LetterNotSent',
  {
    message: Schema.String,
    cause: Schema.Defect(),
  },
) {}
export type LookTrouble = AccessFailure | DatabaseTrouble | NoAnswer | LetterNotSent
const orUndefined = <T>(value: T | null): T | undefined => value ?? undefined

export class Looking {
  readonly kinds: readonly string[] = ['look at the organisation']
  readonly #its: Looks
  constructor(its: Looks) {
    this.#its = its
  }

  ask(organisation: string): Effect.Effect<void, LookTrouble> {
    return this.#its.database.atTheDoor((tx) =>
      Effect.gen(function* () {
        yield* tx.tell(ending.askToLook, { organisation })
      }),
    )
  }
  closeAgain(): Effect.Effect<void, LookTrouble> {
    return Effect.gen({ self: this }, function* () {
      const { outside } = this.#its
      if (outside === undefined) return
      for (const { what, organisation, at } of yield* outside.lastOfEach()) {
        if (what !== 'back')
          yield* this.#its.database.atTheDoor((tx) =>
            tx.tell(ending.closeAgain, {
              organisation,
              why: what === 'deleted' ? 'deleting' : 'moved',
              at: DateTime.toDateUtc(DateTime.makeUnsafe(at)),
            }),
          )
      }
    })
  }
  readonly carryOut = (taken: Taken): Effect.Effect<void, LookTrouble> =>
    Effect.gen({ self: this }, function* () {
      const { database, removeFiles, accessChanged } = this.#its,
        { organisation_id: organisation } = taken
      const found = yield* database.onWith(taken, (tx) => this.#look(tx, organisation))
      if (found === 'changed') accessChanged(organisation)
      if (found !== 'goes') return
      yield* removeFiles(organisation)
      yield* database.onWith(taken, (tx) => tx.tell(ending.deleteRows, {}))
    })
  #look(tx: Transaction, organisation: string): Effect.Effect<'the same' | 'changed' | 'goes', LookTrouble> {
    return Effect.gen({ self: this }, function* () {
      const held = yield* tx.one(ending.hold, {}),
        { options, now } = this.#its
      if (held === undefined || held.closed_for === 'copying' || held.closed_for === 'arriving') return 'the same'
      if (held.closed_for === 'deleting') return 'goes'
      if (held.closed_for === 'asked' || held.closed_for === 'moved')
        return yield* this.#afterItWasClosed(tx, organisation, held)
      const payment = options?.payment
      if (payment === undefined || held.plan === null) return 'the same'
      const paid = yield* this.#planOf(payment, organisation)
      if (paid !== undefined) return yield* this.#goesOn(tx, organisation, held, paid)
      if (held.closed_at !== null) return isOver(held.closed_at, now()) ? yield* this.#goes(tx) : 'the same'
      if (held.ends_at === null) {
        yield* tx.tell(ending.endPlan, { at: now() })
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
          return yield* this.#write(tx, organisation, held, 'first', ended)
        case 'last letter':
          return yield* this.#write(tx, organisation, held, 'last', ended)
        case 'lock':
          return yield* this.#lock(tx, organisation, held, payment)
      }
    })
  }
  #afterItWasClosed(
    tx: Transaction,
    organisation: string,
    { closed_at: closedAt }: Held,
  ): Effect.Effect<'the same' | 'goes', LookTrouble> {
    return Effect.gen({ self: this }, function* () {
      const payment = this.#its.options?.payment
      if (payment !== undefined) {
        yield* this.#answerOf((signal) => payment.close(organisation, signal))
        if ((yield* this.#planOf(payment, organisation)) !== undefined)
          return yield* Effect.die(
            new Error(`The payment company still has a plan for ${organisation}, which is closed`),
          )
      }
      return closedAt !== null && isOver(closedAt, this.#its.now()) ? yield* this.#goes(tx) : 'the same'
    })
  }
  #goesOn(
    tx: Transaction,
    organisation: string,
    held: Held,
    { name, files, agentWork, requests }: Plan,
  ): Effect.Effect<'the same' | 'changed', LookTrouble> {
    return Effect.gen({ self: this }, function* () {
      yield* tx.tell(plan.put, { organisation, name, files, agentWork, requests, waits: false, endsAt: null })
      if (held.closed_at === null) return 'the same'
      yield* tx.tell(ending.reopen, { organisation, at: this.#its.now() })
      return 'changed'
    })
  }
  #write(
    tx: Transaction,
    organisation: string,
    { name }: Held,
    which: 'first' | 'last',
    ended: Ended,
  ): Effect.Effect<'the same', LookTrouble> {
    return Effect.gen({ self: this }, function* (): Effect.fn.Return<'the same', LookTrouble> {
      const { options, origin, now, addressesOf } = this.#its,
        at = now()
      if (options?.letters === undefined) return 'the same'
      const to = yield* addressesOf(
        organisation,
        (yield* tx.all(ending.administrators, {})).map(({ id }) => id),
      )
      if (to.length === 0) return 'the same'
      const locks = locksAt(which === 'first' ? { ...ended, firstLetterAt: at } : { ...ended, lastLetterAt: at })
      const { letters } = options,
        goes = DateTime.toDateUtc(DateTime.add(DateTime.fromDateUnsafe(locks), { days: days.locked })),
        letter = letterFor(which, { organisation, name, to, origin, locks, goes })
      yield* Effect.tryPromise({
        try: () => letters(letter),
        catch: (cause) => new LetterNotSent({ message: wordsOf(cause), cause }),
      })
      yield* tx.tell(ending.noteLetter, { which, at })
      return 'the same'
    })
  }
  #lock(
    tx: Transaction,
    organisation: string,
    held: Held,
    payment: Payment,
  ): Effect.Effect<'the same' | 'changed', LookTrouble> {
    return Effect.gen({ self: this }, function* () {
      yield* this.#answerOf((signal) => payment.close(organisation, signal))
      const paid = yield* this.#planOf(payment, organisation)
      if (paid !== undefined) return yield* this.#goesOn(tx, organisation, held, paid)
      yield* tx.tell(ending.close, { why: 'ended', at: this.#its.now() })
      return 'changed'
    })
  }
  #goes(tx: Transaction): Effect.Effect<'goes', LookTrouble> {
    return Effect.as(tx.tell(ending.beginDeleting, { at: this.#its.now() }), 'goes')
  }
  #planOf(payment: Payment, organisation: string): Effect.Effect<Plan | undefined, LookTrouble> {
    return this.#answerOf((signal) => payment.planOf(organisation, signal))
  }
  #answerOf<T>(ask: (signal: AbortSignal) => Promise<T>): Effect.Effect<T, NoAnswer> {
    const seconds = this.#its.options?.secondsForAnAnswer ?? 10,
      noAnswer = (cause: unknown): NoAnswer => new NoAnswer({ message: 'The payment company did not answer', cause })
    return Effect.tryPromise({ try: ask, catch: noAnswer }).pipe(
      Effect.timeoutOrElse({
        duration: seconds * 1_000,
        orElse: () => Effect.fail(noAnswer(new Cause.TimeoutError(`Nothing came within ${seconds} seconds`))),
      }),
    )
  }
}
