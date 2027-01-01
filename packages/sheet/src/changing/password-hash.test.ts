import { Schema } from 'effect'
import { createHash } from 'node:crypto'
import { describe, expect, it } from 'vitest'
import { KeptXml } from '@office/core'
import { attribute, readXml } from '@office/ooxml'
import { lockedWith, opens, Sha512 } from './password-hash.ts'

const bytes = (n: number): Uint8Array => Uint8Array.from({ length: n }, (_, i) => (i * 37) & 255)
function asExcelDoes(password: string, salt: string, turns: number): string {
  let hash = createHash('sha512').update(Buffer.from(salt, 'base64')).update(Buffer.from(password, 'utf16le')).digest()
  for (let i = 0; i < turns; i++) {
    const count = Buffer.alloc(4)
    count.writeUInt32LE(i)
    hash = createHash('sha512').update(hash).update(count).digest()
  }
  return hash.toString('base64')
}
describe('the password of a protected sheet', () => {
  it('S18 works out SHA-512 as the system does, for each length around a block', () => {
    for (const n of [0, 1, 55, 111, 112, 113, 127, 128, 129, 240, 1_000])
      expect(Buffer.from(new Sha512().digest(bytes(n))).toString('hex')).toBe(
        createHash('sha512').update(bytes(n)).digest('hex'),
      )
  })
  it('S18 writes what the rule of Excel files asks for, and opens only with the right one', () => {
    const kept = lockedWith('Grün 1', 'seed'),
      xml = readXml(kept),
      turns = Number(attribute(xml, 'spinCount'))
    expect(turns).toBe(100_000)
    expect(attribute(xml, 'hashValue')).toBe(asExcelDoes('Grün 1', attribute(xml, 'saltValue') ?? '', turns))
    expect([opens(kept, 'Grün 1'), opens(kept, 'grün 1'), opens(kept, undefined)]).toEqual(['yes', 'no', 'no'])
  })
  it('S18 opens the short marks of older files', () => {
    for (const [password, mark] of [
      ['password', '83AF'],
      ['This is a longer phrase', 'D14E'],
      ['0', 'CE2A'],
      ['01', 'CEED'],
    ] as const) {
      const kept = Schema.decodeUnknownSync(KeptXml)(`<sheetProtection password="${mark}"/>`)
      expect([opens(kept, password), opens(kept, `${password}x`)]).toEqual(['yes', 'no'])
    }
  })
})
