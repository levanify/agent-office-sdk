import { createPublicKey, generateKeyPairSync, type KeyObject } from 'node:crypto'
import { isRefusal, refuse, type Refusal } from '@office/core'

export const algorithms = ['EdDSA', 'ES256', 'RS256'] as const
export type Algorithm = (typeof algorithms)[number]
export interface PublicKey { readonly algorithm: Algorithm; readonly text: string }
export type GivenKey = string | Readonly<Record<string, unknown>>

const textOf = (key: KeyObject): string => key.export({ type: 'spki', format: 'pem' }).toString()
const isPrivate = (given: GivenKey): boolean => (typeof given === 'string' ? given.includes('PRIVATE KEY') : 'd' in given || 'k' in given)
function opened(given: GivenKey): KeyObject | Refusal {
  try { return typeof given === 'string' ? createPublicKey(given) : createPublicKey({ key: { ...given }, format: 'jwk' }) } catch { return refuse('invalid', 'This is not a public key. Send it as text that begins with "-----BEGIN PUBLIC KEY-----", or as a JSON Web Key') }
}
export function readPublicKey(given: GivenKey): PublicKey | Refusal {
  if (isPrivate(given)) return refuse('invalid', 'This is the secret half of the key, and nothing was saved. Make a new pair, because this one has left your server, and send its public half')
  const key = opened(given)
  if (isRefusal(key)) return key
  const { asymmetricKeyType: kind, asymmetricKeyDetails: details } = key
  if (kind === 'ed25519') return { algorithm: 'EdDSA', text: textOf(key) }
  if (kind === 'ec' && details?.namedCurve === 'prime256v1') return { algorithm: 'ES256', text: textOf(key) }
  if (kind === 'rsa') return (details?.modulusLength ?? 0) >= 2_048 ? { algorithm: 'RS256', text: textOf(key) } : refuse('invalid', 'An RSA key needs at least 2048 bits')
  return refuse('invalid', 'Use an Ed25519 key, a P-256 key, or an RSA key of at least 2048 bits')
}
export function freshPair(): { readonly secret: string; readonly open: PublicKey } {
  const { publicKey, privateKey } = generateKeyPairSync('ed25519')
  return { secret: privateKey.export({ type: 'pkcs8', format: 'pem' }).toString(), open: { algorithm: 'EdDSA', text: textOf(publicKey) } }
}
