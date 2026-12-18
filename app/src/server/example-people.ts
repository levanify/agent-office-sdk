import { randomUUID, sign } from 'node:crypto'
import { z } from 'zod'
import type { AgentDoor } from './example-agent.ts'

export const OfficeKey = z.object({ id: z.string(), algorithm: z.literal('EdDSA'), issuer: z.string(), audience: z.string(), privateKey: z.string() })
export type OfficeKey = z.infer<typeof OfficeKey>
export interface Person { readonly id: string; readonly name: string; readonly email: string }
const Token = z.object({ token: z.string() }), MadeKey = z.object({ key: z.string() }), Me = z.object({ generation: z.string() })

const coded = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url')
function signed({ id, algorithm, issuer, audience, privateKey }: OfficeKey, { id: sub, name, email }: Person): string {
  const now = Math.floor(Date.now() / 1_000), text = `${coded({ alg: algorithm, kid: id, typ: 'JWT' })}.${coded({ iss: issuer, aud: audience, sub, name, email, jti: randomUUID(), iat: now, exp: now + 60 })}`
  return `${text}.${sign(null, Buffer.from(text), privateKey).toString('base64url')}`
}
export class ExamplePeople {
  readonly #office: string
  readonly #key: OfficeKey
  readonly #agents = new Map<string, Promise<AgentDoor>>()
  constructor(office: string, key: OfficeKey) { this.#office = office; this.#key = key }
  async tokenFor(person: Person): Promise<string> { return Token.parse(await this.#ask('/v1/sign-in', { message: signed(this.#key, person) })).token }
  agentOf(person: Person): Promise<AgentDoor> {
    const known = this.#agents.get(person.id) ?? this.#makeAgent(person).catch((error: unknown) => { this.#agents.delete(person.id); throw error })
    this.#agents.set(person.id, known)
    return known
  }
  readonly forgetAgentOf = (person: Person): void => { this.#agents.delete(person.id) }
  async #makeAgent(person: Person): Promise<AgentDoor> {
    const token = await this.tokenFor(person), { key } = MadeKey.parse(await this.#ask('/v1/keys', { name: 'Example agent', onlyReads: false }, token)), { generation } = Me.parse(await this.#ask('/v1/me', undefined, token))
    return { office: this.#office, key, generation }
  }
  async #ask(path: string, body: unknown, token?: string): Promise<unknown> {
    const answer = await fetch(`${this.#office}${path}`, { method: body === undefined ? 'GET' : 'POST', headers: { ...(body === undefined ? {} : { 'content-type': 'application/json' }), ...(token === undefined ? {} : { authorization: `Bearer ${token}` }) }, ...(body === undefined ? {} : { body: JSON.stringify(body) }) })
    if (!answer.ok) throw new Error(`${path} was refused: ${await answer.text()}`)
    return answer.json()
  }
}
