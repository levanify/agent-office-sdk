import { strToU8, unzipSync, zipSync } from 'fflate'
import { describe, expect, it } from 'vitest'
import { unzipped, zipped, type Zippable } from './fast-zip.ts'

const files: readonly Zippable[] = [
  { path: 'a.xml', bytes: strToU8('<a>'.repeat(5_000)), level: 1 },
  { path: 'media/zahl é.bin', bytes: Uint8Array.from({ length: 700 }, (_v, i) => (i * 7919) % 251), level: 6 },
  { path: 'empty', bytes: new Uint8Array(), level: 6 },
  { path: 'plain.txt', bytes: strToU8('kept as it is'), level: 0 },
]
const contents = files.map((f) => [f.path, f.bytes])

describe('packing and unpacking with the engine of the platform', () => {
  it('F01 reads what the portable packer wrote', () => {
    const portable = zipSync(Object.fromEntries(files.map((f) => [f.path, [f.bytes, { level: f.level }] as const])))
    expect([...unzipped(portable)]).toEqual(contents)
  })
  it('F01 writes what the portable packer reads', () => {
    expect(Object.entries(unzipSync(zipped(files)))).toEqual(contents)
    expect([...unzipped(zipped(files))]).toEqual(contents)
  })
  it('F01 writes the same bytes every time', () => {
    const first = zipped(files),
      second = zipped(files.map((f) => ({ ...f, bytes: f.bytes.slice() })))
    expect(second).toEqual(first)
  })
  it('F01 refuses a part that unpacks to more than it says', () => {
    const lying = zipped(files),
      view = new DataView(lying.buffer),
      list = view.getUint32(lying.length - 6, true)
    view.setUint32(list + 24, 100, true)
    expect(() => unzipped(lying)).toThrow()
  })
  it('F01 refuses a file that was cut or changed inside', () => {
    const whole = zipped(files)
    expect(() => unzipped(whole.subarray(0, 200))).toThrow()
    expect(() => unzipped(whole.map((b, i) => (i > 40 && i < 60 ? 0xff : b)))).toThrow()
  })
  it('F01 unpacks only what is wanted', () => {
    expect([...unzipped(zipped(files), (f) => f.name === 'a.xml').keys()]).toEqual(['a.xml'])
  })
})
