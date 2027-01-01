import { Effect } from 'effect'
import { createHash, webcrypto } from 'node:crypto'
import { refuse, type Refusal } from '@office/core'
import { lockedCopy, passwordEncryption, unlocked } from '@office/draw'
import { needsPassword, type Bytes, type HashName } from '@office/ooxml'
import { answerOf } from '../store/db/running.ts'

export interface PasswordWork {
  readonly purpose: 'open' | 'save'
  readonly bytes: Uint8Array
  readonly name: string
  readonly password: string
}
const digest = (name: HashName, bytes: Bytes): Promise<ArrayBuffer> =>
  Promise.resolve(new Uint8Array(createHash(name.replace('-', '')).update(bytes).digest()).buffer)
export const withPassword = Effect.fn('withPassword')(function* ({
  purpose,
  bytes,
  name,
  password,
}: PasswordWork): Effect.fn.Return<Uint8Array | Refusal> {
  const { subtle } = webcrypto,
    provider = passwordEncryption({
      crypto: {
        getRandomValues: (random: Bytes) => webcrypto.getRandomValues(random),
        subtle: {
          digest,
          importKey: (format, key, settings, canLeave, uses) =>
            subtle.importKey(format, key, settings, canLeave, [...uses]),
          encrypt: (...how) => subtle.encrypt(...how),
          decrypt: (...how) => subtle.decrypt(...how),
          sign: (...how) => subtle.sign(...how),
        },
      },
      password: () => Promise.resolve(password),
    }),
    protection = { provider, name, key: '' }
  return yield* answerOf(() => (purpose === 'open' ? unlocked(bytes, protection) : lockedCopy(bytes, protection)))
})
export const passwordNeeded = (bytes: Uint8Array): Refusal | undefined =>
  needsPassword(bytes) ? refuse('password_needed', 'This file is locked with a password') : undefined
