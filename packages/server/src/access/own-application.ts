import { createPublicKey } from 'node:crypto'
import { isRefusal, refuse, type Refusal } from '@office/core'
import { decodeProtectedHeader, errors, jwtVerify, type JWTPayload } from 'jose'
import { z } from 'zod'
import { door } from '../store/together/door.ts'
import { DoorShut, type Database } from '../store/together/transaction.ts'
import type { Started } from './sign-in.ts'
import { whyShut } from './why-shut.ts'

const Claims = z.looseObject({ sub: z.string().min(1).max(255), name: z.string().trim().min(1).max(200), email: z.union([z.email().max(254), z.literal('')]).default(''), iat: z.number(), exp: z.number(), jti: z.string().min(1).max(255).optional(), agent: z.strictObject({ name: z.string().trim().min(1).max(200), onlyReads: z.boolean() }).optional() })
const oldest = 5 * 60, tolerance = 30
const notSigned = 'This message is not signed with a key that we know. Put the ID of your signing key into its header, as "kid"'
const unknownKey = (): Refusal => refuse('not_allowed', notSigned)

export class OwnApplications {
  readonly #database: Database
  readonly #origin: string
  readonly #now: () => Date
  constructor(database: Database, origin: string, now: () => Date) { this.#database = database; this.#origin = origin; this.#now = now }

  async enter(message: string): Promise<Started | Refusal> {
    const which = kidOf(message)
    if (isRefusal(which)) return which
    const key = await this.#database.atTheDoor((tx) => tx.one(door.signingKey, { key: which }))
    if (key === undefined) return unknownKey()
    const payload = await this.#checked(message, key)
    if (isRefusal(payload)) return payload
    const claims = Claims.safeParse(payload)
    if (!claims.success) return refuse('invalid', `The message needs "sub", your own ID of the person, "name", and "email" if there is one. For the key of an agent it also needs "agent", with "name" and "onlyReads". ${claims.error.issues.map((i) => `${i.path.join('.')}: ${i.message}`).join('. ')}`)
    const { sub, name, email, iat, exp, jti, agent } = claims.data, until = new Date((Math.min(exp, iat + oldest) + 2 * tolerance) * 1_000)
    try {
      const made = await this.#database.atTheDoor((tx) => tx.one(door.enterSigned, { key: which, subject: sub, email, name, once: jti ?? null, until, agent: agent?.name ?? null, onlyReads: agent?.onlyReads === true }))
      if (made === undefined) throw new Error('The database gave nothing back')
      return { key: made.key, endsAt: made.ends_at }
    } catch (error) {
      const shut = whyShut(error, this.#now()), no = shut?.refused === 'closed' ? shut : (error instanceof DoorShut ? whyNot(error.reason) : undefined) ?? shut
      if (no === undefined) throw error
      return no
    }
  }
  #checked(message: string, key: { readonly organisation: string; readonly algorithm: string; readonly public_key: string }): Promise<JWTPayload | Refusal> {
    return jwtVerify(message, createPublicKey(key.public_key), {
      algorithms: [key.algorithm], audience: this.#origin, issuer: key.organisation, requiredClaims: ['sub', 'exp', 'iat'], maxTokenAge: oldest, clockTolerance: tolerance, currentDate: this.#now(),
    }).then((r): JWTPayload => r.payload).catch((error: unknown) => {
      if (error instanceof errors.JWTExpired) return refuse('not_allowed', `This message is too old. It is good for at most ${oldest / 60} minutes. Sign a new one each time`)
      if (error instanceof errors.JWTClaimValidationFailed) return refuse('not_allowed', `This message is for somebody else, or not complete. "iss" is ${key.organisation}, "aud" is ${this.#origin}, and "iat" and "exp" are there. Wrong: ${error.claim}`)
      if (error instanceof errors.JOSEError) return unknownKey()
      throw error
    })
  }
}
function kidOf(message: string): string | Refusal {
  if (message.length > 8_000) return unknownKey()
  try { const { kid } = decodeProtectedHeader(message); return kid !== undefined && /^y_\w{10,40}$/.test(kid) ? kid : unknownKey() } catch { return refuse('not_allowed', notSigned) }
}
function whyNot(reason: string): Refusal | undefined {
  if (reason === 'used') return refuse('not_allowed', 'This message was used already. Sign a new one each time')
  if (reason === 'left') return refuse('not_allowed', 'An administrator has removed this person. An administrator can let them back in')
  return reason === 'not_allowed' || reason === 'no_session' ? unknownKey() : undefined
}
