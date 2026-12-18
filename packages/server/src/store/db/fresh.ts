import { createHash, randomBytes } from 'node:crypto'

const letters = '0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz'
export function freshId<const Prefix extends string>(prefix: Prefix): `${Prefix}_${string}` {
  let text = ''
  while (text.length < 22) for (const byte of randomBytes(32)) if (byte < 248 && text.length < 22) text += letters.charAt(byte % 62)
  return `${prefix}_${text}`
}
export const freshKey = (prefix: string): string => `${prefix}_${randomBytes(32).toString('hex')}`
export const printOf = (text: string | Uint8Array): string => createHash('sha256').update(text).digest('hex')
export function inOrder(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(inOrder)
  if (typeof value !== 'object' || value === null) return value
  return Object.fromEntries(Object.entries(value).filter(([, v]) => v !== undefined).sort(([a], [b]) => (a < b ? -1 : 1)).map(([k, v]) => [k, inOrder(v)]))
}
export const printOfContent = (value: unknown): string => printOf(JSON.stringify(inOrder(value)))
