import { bytesOfText, compoundFrom, LockedFile, openLocked, packFiles, unlockedFrom, webCipher } from '@office/ooxml'
import { Result } from 'effect'
import { describe, expect, it } from 'vitest'
import { flatCompound } from './compound-bytes.ts'
import { lockedParts, lockedStandard } from './office-lock.ts'

type Parts = ReadonlyMap<string, Uint8Array>
const secret = 'x',
  plain = packFiles([{ path: 'a', bytes: bytesOfText('hello'.repeat(2_000)), squeeze: false }]),
  agile = lockedParts(plain, secret),
  standard = lockedStandard(plain, secret),
  cipher = webCipher(globalThis.crypto)
function changed(parts: Parts, name: 'EncryptionInfo' | 'EncryptedPackage', change: (bytes: Buffer) => Uint8Array) {
  return flatCompound(new Map([...parts, [name, change(Buffer.from(parts.get(name) ?? []))]]))
}
const said = (change: (text: string) => string) =>
  changed(agile, 'EncryptionInfo', (b) => Buffer.concat([b.subarray(0, 8), Buffer.from(change(b.toString('utf8', 8)))]))
const byteAt = (parts: Parts, at: number, value: number) =>
  changed(parts, 'EncryptionInfo', (b) => b.fill(value, at, at + 1))
const shorter = (bytes: Buffer): Uint8Array => bytes.subarray(0, bytes.length - 3)
const unclear = 'This file is damaged. We cannot read how it was locked',
  unknown = 'This file is locked in a way that we cannot open',
  old = 'This file is locked in an old way that we cannot open'

describe('a locked file that does not open', () => {
  it.each([
    ['a file without a lock', plain, 'This file is not locked with a password. Open it as an ordinary file'],
    [
      'an older file',
      flatCompound(new Map([['WordDocument', plain]])),
      'This is an older Office file. We cannot open its password protection',
    ],
    ['half a description', changed(agile, 'EncryptionInfo', (b) => b.subarray(0, 5)), unclear],
    ['another version', byteAt(agile, 0, 9), unknown],
    ['no key data', said((t) => t.replace(/<keyData[^>]*>/, '')), unclear],
    [
      'a certificate',
      said((t) => t.replaceAll('uri="http', 'uri="x')),
      'This file opens with a certificate and not with a password',
    ],
    ['another cipher', said((t) => t.replace('"AES"', '"RC4"')), unknown],
    ['an impossible size', said((t) => t.replace(/hashSize="\d+"/, 'hashSize="9"')), unclear],
    ['a short salt', said((t) => t.replace(/saltValue="..../, 'saltValue="')), unclear],
    ['impossible work', said((t) => t.replace(/spinCount="\d+"/, 'spinCount="-1"')), unclear],
    [
      'too much work',
      said((t) => t.replace(/spinCount="\d+"/, 'spinCount="1000001"')),
      'Opening this file would take too much work',
    ],
    ['a broken description', said((t) => t.slice(0, -5)), '</encry> closes something that is not open'],
    ['a part with a wrong length', changed(agile, 'EncryptedPackage', shorter), unclear],
    [
      'a changed part',
      changed(agile, 'EncryptedPackage', (b) => b.fill(b.readUInt8(60) ^ 1, 60, 61)),
      'This file is damaged or was changed after it was locked',
    ],
    ['half an old description', changed(standard, 'EncryptionInfo', (b) => b.subarray(0, 30)), unclear],
    ['another old cipher', byteAt(standard, 20, 1), old],
    ['impossible old bits', byteAt(standard, 28, 1), unclear],
    ['an old part with a wrong length', changed(standard, 'EncryptedPackage', shorter), unclear],
  ])('F04 says what is wrong with %s [cap:DO-65]', async (_what, bytes, message) => {
    const opened = await unlockedFrom(cipher, bytes, secret)
    expect(Result.isFailure(opened) ? opened.failure.message : 'opened').toBe(message)
    await expect(openLocked(cipher, bytes, secret)).rejects.toThrow(message)
  })
  it.each([
    ['a current', agile],
    ['an old', standard],
  ])('F04 opens %s lock with its password and with no other [cap:DO-65]', async (_what, parts) => {
    const wrong = await unlockedFrom(cipher, flatCompound(parts), 'y')
    expect(Result.isFailure(wrong) ? wrong.failure : undefined).toEqual(
      new LockedFile({ reason: 'wrong_password', message: 'This password does not open the file' }),
    )
    expect(await openLocked(cipher, flatCompound(parts), secret)).toEqual(plain)
  })
  it('F04 says what is wrong with a container that was cut off [cap:DO-65]', () => {
    const why = (size: number): string => {
      const read = compoundFrom(flatCompound(agile).slice(0, size))
      return Result.isFailure(read) ? read.failure.message : 'opened'
    }
    expect(why(100)).toBe('This file is damaged. It does not begin as an Office container')
    expect(why(4096)).toBe('This file is damaged. A part of its container is missing or used twice')
  })
})
