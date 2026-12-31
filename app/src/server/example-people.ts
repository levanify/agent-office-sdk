import type { HostPerson } from '@agent-access/client'
import { signHostPerson } from '@agent-access/client/effect'
import { Effect, Redacted, Schema } from 'effect'
import { outside } from './outside.ts'

export interface Person {
  readonly id: string
  readonly name: string
}
export interface OfficeSecret {
  readonly address: string
  readonly secret: string
  readonly organisation: { readonly id: string; readonly name: string }
}
const readMe = Schema.decodeUnknownEffect(Schema.Struct({ generation: Schema.String }))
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
      const answer = yield* outside(() =>
        fetch(`${this.#office}/v1/me`, { headers: { authorization: `Bearer ${key}` } }),
      )
      if (!answer.ok)
        return yield* Effect.die(new Error(`Office refused the agent: ${yield* outside(() => answer.text())}`))
      const { generation } = yield* readMe(yield* outside(() => answer.json())).pipe(
        Effect.catchTag('SchemaError', (error) => Effect.die(error)),
      )
      return { office: this.#office, key, generation }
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
