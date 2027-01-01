import { ownData } from '@office/core'
import { type DatabaseTrouble, doorShut } from '../store/db/trouble.ts'
import type { AccessFailure, AgentIdentity, Identity, PeopleShape } from '@agent-access/client/effect'
import type { Refusal } from '@office/core'
import { Effect, Schema } from 'effect'
import { door } from '../store/together/door.ts'
import { type Database, type Visitor } from '../store/together/transaction.ts'
import { onlyPeopleShare } from './roles.ts'
import type { Crowd } from './crowd.ts'
import { aloneOf, isAlone, memberIn, personAlone } from './places.ts'

const Key = Schema.Struct({
  authorization: Schema.optional(Schema.String),
  cookie: Schema.optional(Schema.String),
  place: Schema.optional(Schema.String),
})
export type Shown = typeof Key.Type
export type { Entered } from '../store/together/transaction.ts'
export interface Place {
  readonly id: string
  readonly name: string
  readonly kind: 'organisation' | 'alone' | 'shared'
}
const mostAgents = 500
interface Known {
  readonly identity: Identity
  readonly agent:
    | {
        readonly id: string
        readonly name: string
        readonly organisation: string | null
        readonly scopes: readonly string[]
      }
    | undefined
  readonly asked: string | undefined
}

export const keyFrom = ({ authorization, cookie, place }: Shown): string =>
  JSON.stringify({ authorization, cookie, place })

export class Visitors {
  readonly #people: PeopleShape
  readonly #origin: string
  readonly #crowd: Crowd
  readonly #agents = new Map<string, AgentIdentity | undefined>()
  constructor(people: PeopleShape, origin: string, crowd: Crowd) {
    this.#people = people
    this.#origin = origin
    this.#crowd = crowd
  }

  readonly of = (key: string): Effect.Effect<Visitor, DatabaseTrouble> =>
    Effect.gen({ self: this }, function* () {
      const known = yield* this.#known(key),
        { identity, agent, asked } = known,
        [first] = this.#places(known),
        place = agent?.organisation ?? asked ?? first?.id
      if (place === undefined || (agent !== undefined && !agent.scopes.includes('read')))
        return yield* doorShut('no_session')
      return yield* this.#visits(
        identity,
        place,
        agent === undefined
          ? { app: 'web', appName: 'Agent Office', kind: 'web', onlyReads: false }
          : { app: agent.id, appName: agent.name, kind: 'agent', onlyReads: !agent.scopes.includes('write') },
      )
    })
  readonly behind = (database: Database, addressKey: string): Effect.Effect<Visitor, DatabaseTrouble> =>
    Effect.gen({ self: this }, function* () {
      const its = yield* database.atTheDoor((tx) => tx.one(door.behindAddress, { key: addressKey }))
      if (its === undefined) return yield* doorShut('no_session')
      const now = yield* surely(this.#people.identity(its.person_id)),
        isBelieved = this.#people.kind === 'host' && its.is_recent
      if (now === null ? !isBelieved : now.signedOutAt !== null && its.heard_at.getTime() < Date.parse(now.signedOutAt))
        return yield* doorShut('no_session')
      const principals =
          now === null ? its.principals : its.principals.filter((one) => now.principals.some((p) => p === one)),
        own = memberIn(its.organisation_id, its.person_id),
        alone = personAlone(its.person_id)
      const inAlone = isAlone(its.organisation_id),
        leads =
          now === null ||
          inAlone ||
          now.organizations.some(({ id, role }) => id === its.organisation_id && role === 'admin')
      return {
        organisation: { id: its.organisation_id, name: its.organisation },
        belongs: principals.includes(own) || (inAlone && principals.includes(alone)),
        person: { id: its.person_id, name: its.person },
        own: principals.includes(own) ? own : alone,
        principals,
        app: its.app,
        appName: its.app_name,
        kind: its.kind,
        onlyReads: its.only_reads,
        administrator: its.administrator && leads,
      }
    })
  places(key: string): Effect.Effect<readonly Place[], DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      const known = yield* this.#known(key),
        own = this.#places(known),
        shared = known.agent === undefined ? yield* this.#crowd.sharedWith(known.identity) : []
      return [
        ...own,
        ...shared
          .filter(({ id }) => own.every((one) => one.id !== id))
          .map(({ id, name }): Place => ({ id, name, kind: 'shared' })),
      ]
    })
  }
  placeOf(key: string, file: string): Effect.Effect<string | undefined, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      return yield* this.#crowd.holding((yield* this.#known(key)).identity, file)
    })
  }
  person(key: string): Effect.Effect<Identity, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      return (yield* this.#known(key)).identity
    })
  }
  readonly meet = (key: string, called: string): Effect.Effect<true | Refusal, DatabaseTrouble> =>
    Effect.gen({ self: this }, function* () {
      const { kind, organisation } = yield* this.of(key)
      return kind === 'web' ? yield* surely(this.#crowd.meet(organisation.id, called)) : onlyPeopleShare()
    })

  readonly hearWhoIsThere = (key: string): Effect.Effect<void, DatabaseTrouble> =>
    Effect.gen({ self: this }, function* () {
      yield* this.#crowd.know((yield* this.of(key)).organisation.id, true)
    })

  readonly tellWhatAgentsDo = (
    key: string,
    done: Parameters<PeopleShape['record']>[1],
  ): Effect.Effect<void, DatabaseTrouble> =>
    Effect.gen({ self: this }, function* () {
      const shown = ownData(Schema.fromJsonString(Key))(key)
      if (shown.authorization === undefined) return
      if (!this.#agents.has(shown.authorization)) yield* surely(this.#agent(shown, shown.authorization))
      const its = this.#agents.get(shown.authorization)
      if (its !== undefined) yield* this.#people.record(its, done)
    })
  #agent(shown: Shown, token: string): Effect.Effect<AgentIdentity | undefined, AccessFailure> {
    return Effect.gen({ self: this }, function* () {
      const its = yield* Effect.catchTag(this.#people.agent(this.#request(shown)), 'Respond', () => Effect.undefined)
      this.#agents.delete(token)
      this.#agents.set(token, its)
      for (const oldest of this.#agents.keys()) {
        if (this.#agents.size <= mostAgents) break
        this.#agents.delete(oldest)
      }
      return its
    })
  }

  #known(key: string): Effect.Effect<Known, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      const shown = ownData(Schema.fromJsonString(Key))(key),
        found = yield* surely(this.#who(shown))
      if (found === undefined) return yield* doorShut('no_session')
      return { ...found, asked: shown.place }
    })
  }
  #request({ authorization, cookie }: Shown): Request {
    return new Request(`${this.#origin}/mcp`, {
      headers: {
        ...(authorization === undefined ? {} : { authorization }),
        ...(cookie === undefined ? {} : { cookie }),
      },
    })
  }
  #who(shown: Shown): Effect.Effect<Pick<Known, 'identity' | 'agent'> | undefined, AccessFailure> {
    return Effect.gen({ self: this }, function* () {
      const person = yield* this.#people.who(this.#request(shown))
      if (person !== null) return { identity: person, agent: undefined }
      if (shown.authorization === undefined) return undefined
      const its = yield* this.#agent(shown, shown.authorization)
      return its === undefined
        ? undefined
        : { identity: its, agent: { ...its.agent, organisation: its.organization, scopes: its.scopes } }
    })
  }
  #places({ identity, agent }: Known): readonly Place[] {
    const { person } = identity,
      all = identity.organizations
        .filter(({ id }) => agent === undefined || agent.organisation === null || id === agent.organisation)
        .map(({ id, name }): Place => ({ id, name, kind: 'organisation' }))
    return this.#people.kind === 'me' || !identity.principals.some((p) => p === personAlone(person.id))
      ? all
      : [...all, { id: aloneOf(identity), name: 'Only me', kind: 'alone' }]
  }
  #visits(
    identity: Identity,
    place: string,
    by: Pick<Visitor, 'app' | 'appName' | 'kind' | 'onlyReads'>,
  ): Effect.Effect<Visitor, DatabaseTrouble> {
    return Effect.gen({ self: this }, function* () {
      const { person, principals } = identity,
        its = { person: { id: person.id, name: person.name }, principals, ...by }
      if (place === aloneOf(identity)) {
        if (this.#people.kind === 'me' || !principals.some((p) => p === personAlone(person.id)))
          return yield* doorShut('no_session')
        return {
          ...its,
          organisation: { id: place, name: 'Only me' },
          belongs: true,
          own: personAlone(person.id),
          administrator: true,
        }
      }
      const organisation = identity.organizations.find(({ id }) => id === place)
      yield* this.#crowd.know(place)
      if (organisation === undefined)
        return {
          ...its,
          organisation: { id: place, name: '' },
          belongs: false,
          own: personAlone(person.id),
          administrator: false,
        }
      return {
        ...its,
        organisation: { id: place, name: organisation.name },
        belongs: true,
        own: memberIn(place, person.id),
        administrator: organisation.role === 'admin',
      }
    })
  }
}
export const surely = <T>(
  asked: Effect.Effect<T, AccessFailure | DatabaseTrouble>,
): Effect.Effect<T, DatabaseTrouble> =>
  Effect.catchTag(asked, ['AccessUnreachable', 'AccessRefused'], ({ code }) =>
    Effect.fail(doorShut(code === 'upstream' ? 'unsure' : 'no_session')),
  )
