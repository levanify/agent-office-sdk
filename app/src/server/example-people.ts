import type { HostPerson } from '@agent-access/client'
import { signHostPerson } from '@agent-access/client/effect'
import { Effect, Redacted, Schema } from 'effect'

export interface Person {
  readonly id: string
  readonly name: string
}
export interface OfficeSecret {
  readonly address: string
  readonly secret: string
  readonly organisation: { readonly id: string; readonly name: string }
}
const Me = Schema.Struct({ generation: Schema.String })
const lasts = 3_600

export class ExamplePeople {
  readonly #office: string
  readonly #agent: string
  readonly #its: OfficeSecret
  constructor(office: string, its: OfficeSecret, agent = 'Example agent') {
    this.#agent = agent
    this.#office = office
    this.#its = its
  }
  tokenFor(person: Person): Effect.Effect<string> {
    return this.#sign(person)
  }
  agentOf(person: Person) {
    return Effect.gen({ self: this }, function* () {
      const key = yield* this.#sign(person, {
        id: 'example-agent',
        name: this.#agent,
        scopes: ['read', 'write'],
        organization: this.#its.organisation.id,
      })
      const answer = yield* Effect.promise(() =>
        fetch(`${this.#office}/v1/me`, { headers: { authorization: `Bearer ${key}` } }),
      )
      if (!answer.ok) throw new Error(`Office refused the agent: ${yield* Effect.promise(() => answer.text())}`)
      return {
        office: this.#office,
        key,
        generation: Schema.decodeUnknownSync(Me)(yield* Effect.promise(() => answer.json())).generation,
      }
    })
  }
  #sign({ id, name }: Person, agent?: NonNullable<HostPerson['agent']>): Effect.Effect<string> {
    const { address, secret, organisation } = this.#its
    return signHostPerson(
      Redacted.make(secret),
      address,
      { id, name, organizations: [{ ...organisation, role: 'admin' }], ...(agent === undefined ? {} : { agent }) },
      lasts,
    )
  }
}
