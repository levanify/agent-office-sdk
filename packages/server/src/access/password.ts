import { randomBytes, scrypt, timingSafeEqual } from 'node:crypto'

const cost = { N: 32_768, r: 8, p: 1, maxmem: 64 * 1024 * 1024 } as const
const worked = (password: string, salt: string): Promise<Buffer> => new Promise((done, failed) => {
  scrypt(password.normalize('NFKC'), Buffer.from(salt, 'hex'), 32, cost, (error, key) => { if (error === null) done(key); else failed(error) })
})
export interface HashedPassword { readonly salt: string; readonly hash: string }
export async function hashPassword(password: string): Promise<HashedPassword> {
  const salt = randomBytes(16).toString('hex')
  return { salt, hash: (await worked(password, salt)).toString('hex') }
}
export async function isPassword(password: string, kept: HashedPassword | undefined): Promise<boolean> {
  const against = kept ?? { salt: '00'.repeat(16), hash: '00'.repeat(32) }
  const same = timingSafeEqual(await worked(password, against.salt), Buffer.from(against.hash, 'hex'))
  return same && kept !== undefined
}
