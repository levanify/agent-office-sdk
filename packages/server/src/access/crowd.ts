import { Effect } from 'effect'
import type { DatabaseTrouble } from '../store/db/trouble.ts'
import type { AccessFailure, Identity, PeopleShape } from '@agent-access/client/effect'
import type { Principal } from '@agent-access/client'
import { refuse, type Refusal } from '@office/core'
import { crowd } from '../store/together/crowd.ts'
import { aside, Going } from '../store/together/going.ts'
import type { Database } from '../store/together/transaction.ts'
import { isAlone, principalIn } from './places.ts'

const fresh = 60_000,
  atOnce = 200,
  mostRemembered = 10_000

export class Crowd {
  readonly #people: PeopleShape
  readonly #database: () => Database
  readonly #now: () => Date
  readonly #report: (error: unknown) => void
  readonly #heard = new Map<string, number>()
  readonly #asking = new Going<void, DatabaseTrouble>()
  constructor(people: PeopleShape, database: () => Database, now: () => Date, report: (error: unknown) => void) {
    this.#report = report
    this.#people = people
    this.#database = database
    this.#now = now
  }

  know(organisation: string, isNew = false): Effect.Effect<void, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      if (isAlone(organisation)) return
      const at = this.#heard.get(organisation)
      if (!isNew && at !== undefined && this.#now().getTime() - at < fresh) return
      const asking = this.#asking.join(organisation, this.#ask(organisation))
      if (isNew || at === undefined) yield* asking
      else aside(this.#report, asking)
    })
  }
  meet(organisation: string, asked: string): Effect.Effect<true | Refusal, AccessFailure | DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      if (isAlone(organisation))
        return refuse(
          'invalid',
          'This belongs to you alone, so it cannot be shared. Make it in an organisation to work on it with others',
        )
      const called = principalIn(asked)
      if (called === undefined)
        return refuse(
          'invalid',
          'Share with a person, a group or an organisation, by the ID that the list of people gives',
        )
      const [its] = yield* this.#people.call('describe', { principals: [called] })
      if (its === undefined || its.organization !== organisation)
        return refuse('not_found', 'Nobody in this organisation has this ID')
      if (its.kind === 'invite' && !(yield* this.#people.rules(organisation)).shareOutside)
        return refuse(
          'not_allowed',
          'Your organisation does not allow sharing with people outside it. Ask an administrator',
        )
      yield* this.#hear(organisation, [called])
      return true
    })
  }
  sharedWith({
    principals,
  }: Identity): Effect.Effect<readonly { readonly id: string; readonly name: string }[], DatabaseTrouble> {
    return this.#database().onceAtTheDoor((tx) => tx.all(crowd.sharedFrom, { principals }))
  }
  holding({ principals }: Identity, file: string): Effect.Effect<string | undefined, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      return (yield* this.#database().onceAtTheDoor((tx) => tx.one(crowd.holdsFile, { file, principals })))?.id
    })
  }

  #ask(organisation: string): Effect.Effect<void, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
        const asked = (yield* this.#database().onceAtTheDoor((tx) =>
          tx.all(crowd.asksAbout, { organisation }),
        )).flatMap(({ principal }) => principalIn(principal) ?? [])
        for (let at = 0; at < asked.length; at += atOnce) yield* this.#hear(organisation, asked.slice(at, at + atOnce))
        if (asked.length > 0) this.#remember(organisation)
    }).pipe(
      Effect.catchTag(['AccessRefused', 'AccessUnreachable'], (error) =>
        Effect.sync(() => {
          this.#report(error)
        }),
      ),
    )
  }
  #hear(organisation: string, asked: readonly Principal[]): Effect.Effect<void, AccessFailure | DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      const principals = [...asked],
        [members, listed] = yield* Effect.all(
          [this.#people.call('members', { principals }), this.#people.call('describe', { principals })],
          { concurrency: 'unbounded' },
        ),
        names = new Map(listed.map((one) => [one.principal, one])),
        canLack = this.#people.kind !== 'host'
      const heard = members.map(({ principal, people, more }) => ({
        principal,
        kind: names.get(principal)?.kind,
        called: names.get(principal)?.name,
        people: people.map(({ id, name }) => ({ id, name })),
        whole: canLack && !more,
      }))
      yield* this.#database().onceAtTheDoor((tx) => tx.tell(crowd.hear, { organisation, heard: JSON.stringify(heard) }))
    })
  }
  #remember(organisation: string): void {
    this.#heard.delete(organisation)
    this.#heard.set(organisation, this.#now().getTime())
    for (const oldest of this.#heard.keys()) {
      if (this.#heard.size <= mostRemembered) break
      this.#heard.delete(oldest)
    }
  }
}
