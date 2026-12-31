import { signHostPerson, type HostPerson } from '@agent-access/client'
import { Schema } from 'effect'
import type { AgentDoor } from './example-agent.ts'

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
  tokenFor(person: Person): Promise<string> {
    return this.#sign(person)
  }
  async agentOf(person: Person): Promise<AgentDoor> {
    const key = await this.#sign(person, {
      id: 'example-agent',
      name: this.#agent,
      scopes: ['read', 'write'],
      organization: this.#its.organisation.id,
    })
    const answer = await fetch(`${this.#office}/v1/me`, { headers: { authorization: `Bearer ${key}` } })
    if (!answer.ok) throw new Error(`Office refused the agent: ${await answer.text()}`)
    return { office: this.#office, key, generation: Schema.decodeUnknownSync(Me)(await answer.json()).generation }
  }
  #sign({ id, name }: Person, agent?: NonNullable<HostPerson['agent']>): Promise<string> {
    const { address, secret, organisation } = this.#its
    return signHostPerson(
      secret,
      address,
      { id, name, organizations: [{ ...organisation, role: 'admin' }], ...(agent === undefined ? {} : { agent }) },
      { seconds: lasts },
    )
  }
}
