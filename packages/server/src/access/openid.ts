import { createHash, randomBytes } from 'node:crypto'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { createRemoteJWKSet, errors, jwtVerify, type JWTPayload } from 'jose'
import { z } from 'zod'
import type { Database } from '../store/together/transaction.ts'
import type { Confirmed } from './sign-in.ts'
import { SingleUse } from './single-use.ts'

export interface Provider {
  readonly name: string
  readonly title: string
  readonly issuer: string
  readonly client: string
  readonly secret?: string
  readonly trustsEmail?: boolean
}
const Going = z.object({ nonce: z.string(), verifier: z.string(), next: z.string(), invite: z.string().optional() })
export interface Back { readonly who: Confirmed; readonly next: string; readonly invite: string | undefined }

const About = z.looseObject({ issuer: z.string(), authorization_endpoint: z.url(), token_endpoint: z.url(), jwks_uri: z.url() })
type About = z.infer<typeof About>
const Tokens = z.looseObject({ id_token: z.string() })
const Claims = z.looseObject({ sub: z.string().min(1), email: z.string().optional(), email_verified: z.union([z.boolean(), z.string()]).optional(), name: z.string().optional(), preferred_username: z.string().optional(), nonce: z.string() })
const lasts = 600, patience = 10_000
const fresh = (): string => randomBytes(32).toString('base64url')
const ranOut = (error: unknown): boolean => error instanceof Error && (error.name === 'TimeoutError' || ranOut(error.cause))
const failed = (): Refusal => refuse('not_allowed', 'This sign-in did not work. Begin again')

export class OpenId {
  readonly provider: Provider
  readonly #back: string
  readonly #now: () => Date
  readonly #going: SingleUse<z.infer<typeof Going>>
  #about: Promise<{ readonly about: About; readonly keys: ReturnType<typeof createRemoteJWKSet> }> | undefined
  constructor(provider: Provider, back: string, now: () => Date, database: Database) { this.provider = provider; this.#back = back; this.#now = now; this.#going = new SingleUse(database, `sign-in with ${provider.name}`, lasts, Going) }

  #known(): Promise<{ readonly about: About; readonly keys: ReturnType<typeof createRemoteJWKSet> }> {
    this.#about ??= this.#ask().catch((error: unknown) => { this.#about = undefined; throw new Error(`The sign-in service ${this.provider.name} cannot be reached`, { cause: error }) })
    return this.#about
  }
  async #ask(): Promise<{ readonly about: About; readonly keys: ReturnType<typeof createRemoteJWKSet> }> {
    const answer = await fetch(`${this.provider.issuer.replace(/\/$/, '')}/.well-known/openid-configuration`, { signal: AbortSignal.timeout(patience), redirect: 'error' }), about = About.parse(await answer.json())
    if (about.issuer !== this.provider.issuer) throw new Error('The sign-in service calls itself by another name')
    return { about, keys: createRemoteJWKSet(new URL(about.jwks_uri)) }
  }
  begin(next: string, invite: string | undefined): Promise<{ readonly url: string; readonly state: string } | Refusal> { return this.#inTime(this.#begin(next, invite)) }
  finish(state: string, code: string): Promise<Back | Refusal> { return this.#inTime(this.#finish(state, code)) }
  async #inTime<T>(work: Promise<T>): Promise<T | Refusal> {
    try { return await work } catch (error) {
      if (!ranOut(error)) throw error
      return refuse('took_too_long', `${this.provider.title} did not answer within ${patience / 1_000} seconds. Begin again`)
    }
  }
  async #begin(next: string, invite: string | undefined): Promise<{ readonly url: string; readonly state: string }> {
    const { about } = await this.#known(), nonce = fresh(), verifier = fresh(), state = await this.#going.keep({ nonce, verifier, next, invite }), url = new URL(about.authorization_endpoint)
    const challenge = createHash('sha256').update(verifier).digest('base64url')
    for (const [name, value] of Object.entries({ response_type: 'code', client_id: this.provider.client, redirect_uri: this.#back, scope: 'openid email profile', state, nonce, code_challenge: challenge, code_challenge_method: 'S256' })) url.searchParams.set(name, value)
    return { url: url.href, state }
  }
  async #finish(state: string, code: string): Promise<Back | Refusal> {
    const going = await this.#going.take(state)
    if (going === undefined) return refuse('not_allowed', 'This sign-in took too long. Begin again')
    const { about, keys } = await this.#known(), { client, secret, issuer } = this.provider
    const answer = await fetch(about.token_endpoint, {
      method: 'POST', signal: AbortSignal.timeout(patience), redirect: 'error', headers: { accept: 'application/json', ...(secret === undefined ? {} : { authorization: `Basic ${Buffer.from(`${encodeURIComponent(client)}:${encodeURIComponent(secret)}`).toString('base64')}` }) },
      body: new URLSearchParams({ grant_type: 'authorization_code', code, redirect_uri: this.#back, code_verifier: going.verifier, ...(secret === undefined ? { client_id: client } : {}) }),
    })
    if (!answer.ok) return failed()
    const tokens = Tokens.safeParse(await answer.json())
    if (!tokens.success) return failed()
    const payload = await jwtVerify(tokens.data.id_token, keys, { issuer, audience: client, algorithms: ['RS256', 'PS256', 'ES256', 'EdDSA'], requiredClaims: ['sub', 'exp', 'iat', 'nonce'], maxTokenAge: '10 minutes', clockTolerance: 30, currentDate: this.#now() }).then((r): JWTPayload => r.payload).catch((error: unknown) => {
      if (error instanceof errors.JOSEError) return failed()
      throw error
    })
    if (isRefusal(payload)) return payload
    const claims = Claims.safeParse(payload)
    if (!claims.success || claims.data.nonce !== going.nonce || ('azp' in payload && payload['azp'] !== client)) return failed()
    const { sub, email = '', email_verified: checked, name, preferred_username: called } = claims.data
    return { who: { issuer, subject: sub, email, emailChecked: email !== '' && (checked === true || checked === 'true' || this.provider.trustsEmail === true), name: name ?? called ?? (email === '' ? 'Someone' : email) }, next: going.next, invite: going.invite }
  }
}
