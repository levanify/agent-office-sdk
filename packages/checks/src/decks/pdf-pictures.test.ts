import { readFile } from 'node:fs/promises'
import { crc32, deflateSync } from 'node:zlib'
import { isRefusal } from '@office/core'
import { pages, readDeck } from '@office/deck'
import { loadFonts } from '@office/draw'
import { OfficePackage, unpackFiles } from '@office/ooxml'
import { pagesToPdf } from '@office/server'
import { expect, it } from 'vitest'
import { asFile, filled } from './try-deck.ts'

const fonts = await loadFonts((file) => readFile(new URL('../../../draw/fonts/' + file, import.meta.url)))
const steps = [
  [0, 0, 8, 8],
  [4, 0, 8, 8],
  [0, 4, 4, 8],
  [2, 0, 4, 4],
  [0, 2, 2, 4],
  [1, 0, 2, 2],
  [0, 1, 1, 2],
] as const
function chunk(name: string, body: Uint8Array): Buffer {
  const said = Buffer.concat([Buffer.from(name, 'latin1'), body]),
    length = Buffer.alloc(4),
    sum = Buffer.alloc(4)
  length.writeUInt32BE(body.length)
  sum.writeUInt32BE(crc32(said))
  return Buffer.concat([length, said, sum])
}
const png = (colour: number, woven: number, rows: readonly number[], more: readonly Buffer[] = []): Buffer =>
  Buffer.concat([
    Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]),
    chunk('IHDR', Buffer.from([0, 0, 0, 8, 0, 0, 0, 8, 8, colour, 0, 0, woven])),
    ...more,
    chunk('IDAT', deflateSync(Buffer.from(rows))),
    chunk('IEND', Buffer.alloc(0)),
  ])
const woven = png(
  6,
  1,
  steps.flatMap(([left, top, across, down]) =>
    Array.from({ length: Math.ceil((8 - top) / down) }, () => [
      0,
      ...Array.from({ length: Math.ceil((8 - left) / across) }, () => [200, 40, 40, 255]).flat(),
    ]).flat(),
  ),
)
const clearInks = png(3, 0, Array.from({ length: 8 }, () => [0, 2, 2, 2, 2, 2, 2, 0, 1]).flat(), [
  chunk('PLTE', Buffer.from([255, 255, 255, 0, 0, 0, 200, 40, 40])),
  chunk('tRNS', Buffer.from([0, 0, 255])),
])

async function drawnInPdf(picture: Uint8Array) {
  const files = new Map(
    [...unpackFiles(asFile(filled().deck))].map(([path, bytes]) => [path, path.endsWith('.png') ? picture : bytes]),
  )
  const planned = pages(readDeck(new OfficePackage(files).save()).deck, 'Slide 2', fonts)
  if (isRefusal(planned)) throw new Error(planned.message)
  const { bytes, notExact } = await pagesToPdf(planned, fonts, { title: 'Pictures', made: new Date(0) }),
    drawn = [
      ...Buffer.from(bytes)
        .toString('latin1')
        .matchAll(/<<[^]*?>>/g),
    ]
      .map(([said]) => said)
      .filter((said) => /\/Subtype \/Image\b/.test(said) && /\/Width 8\b/.test(said) && !/DeviceGray/.test(said))
  return { pictures: drawn.length, notExact }
}
it('T14 keeps a woven PNG in the PDF of a deck [cap:SL-63]', async () => {
  expect(await drawnInPdf(woven)).toEqual({ pictures: 1, notExact: [] })
})
it('T14 keeps a PNG with two clear colours in the PDF of a deck [cap:SL-63]', async () => {
  expect(await drawnInPdf(clearInks)).toEqual({ pictures: 1, notExact: [] })
})
