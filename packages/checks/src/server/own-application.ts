import { createHmac, createPublicKey, generateKeyPairSync, sign, type KeyObject } from 'node:crypto'
import { z } from 'zod'

export interface SigningKey { readonly id: string; readonly secret: KeyObject; readonly algorithm: 'EdDSA' | 'ES256' | 'RS256'; readonly issuer: string; readonly audience: string }
export type Claims = Readonly<Record<string, unknown>>

const coded = (value: unknown): string => Buffer.from(JSON.stringify(value)).toString('base64url')
export const pairOf = (algorithm: SigningKey['algorithm']): { readonly publicKey: KeyObject; readonly privateKey: KeyObject } =>
  (algorithm === 'EdDSA' ? generateKeyPairSync('ed25519') : algorithm === 'ES256' ? generateKeyPairSync('ec', { namedCurve: 'P-256' }) : generateKeyPairSync('rsa', { modulusLength: 2048 }))
const claimsFor = (key: SigningKey, more: Claims): Claims => {
  const now = Math.floor(Date.now() / 1000), all: Claims = { iss: key.issuer, aud: key.audience, sub: 'user-1', name: 'Nia', email: 'nia@customer.test', iat: now, exp: now + 60, ...more }
  return Object.fromEntries(Object.entries(all).filter(([, v]) => v !== undefined))
}
export function messageFrom(key: SigningKey, more: Claims = {}, header: Claims = {}): string {
  const text = `${coded({ alg: key.algorithm, kid: key.id, typ: 'JWT', ...header })}.${coded(claimsFor(key, more))}`
  const signature = key.algorithm === 'ES256' ? sign('sha256', Buffer.from(text), { key: key.secret, dsaEncoding: 'ieee-p1363' }) : sign(key.algorithm === 'EdDSA' ? null : 'sha256', Buffer.from(text), key.secret)
  return `${text}.${signature.toString('base64url')}`
}
export const unsigned = (key: SigningKey): string => `${coded({ alg: 'none', kid: key.id })}.${coded(claimsFor(key, {}))}.`
export function signedWithThePublicHalf(key: SigningKey): string {
  const text = `${coded({ alg: 'HS256', kid: key.id })}.${coded(claimsFor(key, {}))}`
  return `${text}.${createHmac('sha256', createPublicKey(key.secret).export({ type: 'spki', format: 'pem' })).update(text).digest('base64url')}`
}
export function changed(message: string, claims: Claims): string {
  const [head = '', body = '', signature = ''] = message.split('.')
  return `${head}.${coded({ ...z.record(z.string(), z.unknown()).parse(JSON.parse(Buffer.from(body, 'base64url').toString('utf8'))), ...claims })}.${signature}`
}
