import { crc32, deflateSync } from 'node:zlib'
import { expect, it } from 'vitest'
import { faultOfPng } from './broken-png.ts'

function chunk(name: string, body: Uint8Array): Buffer {
  const said = Buffer.concat([Buffer.from(name, 'latin1'), body]),
    size = Buffer.alloc(4),
    sum = Buffer.alloc(4)
  size.writeUInt32BE(body.length)
  sum.writeUInt32BE(crc32(said))
  return Buffer.concat([size, said, sum])
}
const isBroken = (bytes: Uint8Array): boolean => faultOfPng(bytes)?.refused === 'invalid'
const png = (colour: number, woven: number, data: Uint8Array, more: readonly Buffer[] = []): Buffer =>
  Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk('IHDR', Buffer.from([0, 0, 0, 8, 0, 0, 0, 8, 8, colour, 0, 0, woven])),
    ...more,
    chunk('IDAT', data.subarray(0, 5)),
    chunk('IDAT', data.subarray(5)),
    chunk('IEND', Buffer.alloc(0)),
  ])
it('T14 tells a PNG that only needs to be drawn again from one whose pixels are damaged [cap:SL-63]', () => {
  const packed = deflateSync(Buffer.alloc(200, 7)),
    inks = [chunk('PLTE', Buffer.alloc(6)), chunk('tRNS', Buffer.from([0, 0]))],
    spoilt = Uint8Array.from(packed).fill(0xff, 2, 8),
    woven = png(6, 1, packed)
  expect({
    woven: isBroken(woven),
    'two clear colours': isBroken(png(3, 0, packed, inks)),
    'no PNG': isBroken(Buffer.from('BM and more')),
    'more pixels than it may unpack': faultOfPng(woven, 100) !== undefined,
    'woven, with damaged pixels': isBroken(png(6, 1, spoilt)),
    'two clear colours, with damaged pixels': isBroken(png(3, 0, spoilt, inks)),
    'half of its pixels': isBroken(png(6, 1, packed.subarray(0, packed.length - 6))),
    'cut off': isBroken(woven.subarray(0, woven.length - 20)),
  }).toEqual({
    woven: false,
    'two clear colours': false,
    'no PNG': false,
    'more pixels than it may unpack': false,
    'woven, with damaged pixels': true,
    'two clear colours, with damaged pixels': true,
    'half of its pixels': true,
    'cut off': true,
  })
})
