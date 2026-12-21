import { crc32 } from 'node:zlib'
import { expect, test } from 'vitest'
import { intactPng } from './png.ts'

test('H09 keeps empty PNG data chunks contiguous with the rest of the image [cap:HOST-2216] [cap:POWERPOINT-REFRESH]', () => {
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64')
  const empty = Buffer.from('000000004944415435af061e', 'hex')
  const note = Buffer.from('000000037445587461006200000000', 'hex')
  note.writeUInt32BE(crc32(note.subarray(4, -4)), note.length - 4)
  const insert = (...parts: readonly Uint8Array[]) => Buffer.concat([png.subarray(0, 33), ...parts, png.subarray(33)]).toString('base64')
  expect(intactPng(insert(note, empty))).toBe(true)
  expect(intactPng(insert(empty, note))).toBe(false)
})
