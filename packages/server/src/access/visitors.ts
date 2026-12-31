import { AccessError, type Identity, type People } from '@agent-access/client'
import type { Refusal } from '@office/core'
import { Schema } from 'effect'
import { door } from '../store/together/door.ts'
import { DoorShut, type Database, type Visitor } from '../store/together/transaction.ts'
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
type Agent = Exclude<Awaited<ReturnType<People['agent']>>, Response>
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
  readonly #people: People
  readonly #origin: string
  readonly #crowd: Crowd
  readonly #agents = new Map<string, Agent | undefined>()
  constructor(people: People, origin: string, crowd: Crowd) {
    this.#people = people
    this.#origin = origin
    this.#crowd = crowd
  }

  readonly of = async (key: string): Promise<Visitor> => {
    const known = await this.#known(key),
      { identity, agent, asked } = known,
      [first] = this.#places(known),
      place = agent?.organisation ?? asked ?? first?.id
    if (place === undefined || (agent !== undefined && !agent.scopes.includes('read'))) throw new DoorShut('no_session')
    return this.#visits(
      identity,
      place,
      agent === undefined
        ? { app: 'web', appName: 'Agent Office', kind: 'web', onlyReads: false }
        : { app: agent.id, appName: agent.name, kind: 'agent', onlyReads: !agent.scopes.includes('write') },
    )
  }
  readonly behind = async (database: Database, addressKey: string): Promise<Visitor> => {
    const its = await database.atTheDoor((tx) => tx.one(door.behindAddress, { key: addressKey }))
    if (its === undefined) throw new DoorShut('no_session')
    const now = await surely(() => this.#people.identity(its.person_id)),
      isBelieved = this.#people.kind === 'host' && its.is_recent
    if (now === null ? !isBelieved : now.signedOutAt !== null && its.heard_at < new Date(now.signedOutAt))
      throw new DoorShut('no_session')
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
  }
  async places(key: string): Promise<readonly Place[]> {
    const known = await this.#known(key),
      own = this.#places(known),
      shared = known.agent === undefined ? await this.#crowd.sharedWith(known.identity) : []
    return [
      ...own,
      ...shared
        .filter(({ id }) => own.every((one) => one.id !== id))
        .map(({ id, name }): Place => ({ id, name, kind: 'shared' })),
    ]
  }
  async placeOf(key: string, file: string): Promise<string | undefined> {
    return this.#crowd.holding((await this.#known(key)).identity, file)
  }
  async person(key: string): Promise<Identity> {
    return (await this.#known(key)).identity
  }
  readonly meet = async (key: string, called: string): Promise<true | Refusal> => {
    const { kind, organisation } = await this.of(key)
    return kind === 'web' ? surely(() => this.#crowd.meet(organisation.id, called)) : onlyPeopleShare()
  }

  readonly hearWhoIsThere = async (key: string): Promise<undefined> => {
    await this.#crowd.know((await this.of(key)).organisation.id, true)
  }

  readonly tellWhatAgentsDo = async (key: string, done: Parameters<People['record']>[1]): Promise<void> => {
    const shown = Schema.decodeUnknownSync(Key)(JSON.parse(key))
    if (shown.authorization === undefined) return
    if (!this.#agents.has(shown.authorization)) await this.#agent(shown, shown.authorization)
    const its = this.#agents.get(shown.authorization)
    if (its !== undefined) this.#people.record(its, done)
  }
  async #agent(shown: Shown, token: string): Promise<Agent | undefined> {
    const said = await this.#people.agent(this.#request(shown)),
      its = said instanceof Response ? undefined : said
    this.#agents.delete(token)
    this.#agents.set(token, its)
    for (const oldest of this.#agents.keys()) {
      if (this.#agents.size <= mostAgents) break
      this.#agents.delete(oldest)
    }
    return its
  }

  async #known(key: string): Promise<Known> {
    const shown = Schema.decodeUnknownSync(Key)(JSON.parse(key)),
      found = await surely(() => this.#who(shown))
    if (found === undefined) throw new DoorShut('no_session')
    return { ...found, asked: shown.place }
  }
  #request({ authorization, cookie }: Shown): Request {
    return new Request(`${this.#origin}/mcp`, {
      headers: {
        ...(authorization === undefined ? {} : { authorization }),
        ...(cookie === undefined ? {} : { cookie }),
      },
    })
  }
  async #who(shown: Shown): Promise<Pick<Known, 'identity' | 'agent'> | undefined> {
    const person = await this.#people.who(this.#request(shown))
    if (person !== null) return { identity: person, agent: undefined }
    if (shown.authorization === undefined) return undefined
    const its = await this.#agent(shown, shown.authorization)
    return its === undefined
      ? undefined
      : { identity: its, agent: { ...its.agent, organisation: its.organization, scopes: its.scopes } }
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
  async #visits(
    identity: Identity,
    place: string,
    by: Pick<Visitor, 'app' | 'appName' | 'kind' | 'onlyReads'>,
  ): Promise<Visitor> {
    const { person, principals } = identity,
      its = { person: { id: person.id, name: person.name }, principals, ...by }
    if (place === aloneOf(identity)) {
      if (this.#people.kind === 'me' || !principals.some((p) => p === personAlone(person.id)))
        throw new DoorShut('no_session')
      return {
        ...its,
        organisation: { id: place, name: 'Only me' },
        belongs: true,
        own: personAlone(person.id),
        administrator: true,
      }
    }
    const organisation = identity.organizations.find(({ id }) => id === place)
    await this.#crowd.know(place)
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
  }
}
async function surely<T>(ask: () => Promise<T>): Promise<T> {
  try {
    return await ask()
  } catch (error) {
    if (error instanceof AccessError && error.code === 'upstream') throw new DoorShut('unsure')
    if (error instanceof AccessError) throw new DoorShut('no_session')
    throw error
  }
}
