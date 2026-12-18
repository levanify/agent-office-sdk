import { expect, it } from 'vitest'
import { bytesOfText, textOfBytes } from '@office/ooxml'
import { withoutMetadata } from './without-metadata.ts'

const secret = 'qxplacezv', latin = (text: string): readonly number[] => Array.from(text, (c) => c.charCodeAt(0))
const says = (bytes: Uint8Array | undefined): string => (bytes === undefined ? 'nothing' : Array.from(bytes, (b) => String.fromCharCode(b)).join(''))
const segment = (mark: number, body: readonly number[]): readonly number[] => [0xff, mark, (body.length + 2) >> 8, (body.length + 2) & 255, ...body]
const exif = (turn: number): readonly number[] => [...latin('Exif\0\0MM'), 0, 42, 0, 0, 0, 8, 0, 1, 1, 0x12, 0, 3, 0, 0, 0, 1, 0, turn, 0, 0, 0, 0, 0, 0, ...latin(secret)]
const photo = (turn: number): Uint8Array => Uint8Array.from([
  0xff, 0xd8, ...segment(0xe0, [...latin('JFIF\0'), 1, 2, 1, 0, 72, 0, 72, 1, 1, ...latin(secret)]), ...segment(0xe1, exif(turn)), ...segment(0xe1, latin(`http://ns.adobe.com/xap/1.0/\0${secret}`)), ...segment(0xed, latin(secret)), ...segment(0xfe, latin(secret)),
  ...segment(0xe2, latin(`MPF\0${secret}`)), ...segment(0xe2, latin('ICC_PROFILE\0colours')), ...segment(0xc0, [8, 0, 1, 0, 1, 1, 1, 0x11, 0]), ...segment(0xda, [1, 1, 0, 0, 63, 0]), 1, 2, 0xff, 0, 3, 0xff, 0xd0, 4, 0xff, 0xd9, ...latin(secret),
])

it('P08 takes the place, the author, the small preview and what hangs behind the end out of a photo, and leaves the photo', () => {
  const plain = withoutMetadata(photo(1)), text = says(plain)
  expect(text).not.toContain(secret)
  expect(text).not.toContain('Exif')
  expect(text).toContain('ICC_PROFILE\0colours')
  expect(text.endsWith(says(Uint8Array.from([...segment(0xda, [1, 1, 0, 0, 63, 0]), 1, 2, 0xff, 0, 3, 0xff, 0xd0, 4, 0xff, 0xd9])))).toBe(true)
})
it('P08 keeps which way up a photo is, and nothing else that the camera wrote', () => {
  const text = says(withoutMetadata(photo(6))), at = text.indexOf('Exif\0\0MM')
  expect(text).not.toContain(secret)
  expect(text.charCodeAt(at + 25)).toBe(6)
  expect(says(withoutMetadata(withoutMetadata(photo(6)) ?? new Uint8Array()))).toBe(text)
})
it('P08 leaves the remarks out of GIF, WebP, EMF and SVG pictures', () => {
  const gif = Uint8Array.from([...latin('GIF89a'), 1, 0, 1, 0, 0x80, 0, 0, 0, 0, 0, 255, 255, 255, 0x21, 0xfe, secret.length, ...latin(secret), 0, 0x21, 0xf9, 4, 0, 0, 0, 0, 0, 0x2c, 0, 0, 0, 0, 1, 0, 1, 0, 0, 2, 2, 0x44, 1, 0, 0x3b, ...latin(secret)])
  expect(says(withoutMetadata(gif))).not.toContain(secret)
  expect(withoutMetadata(gif)?.length).toBe(gif.length - secret.length * 2 - 4)
  const part = (name: string, body: readonly number[]): readonly number[] => [...latin(name), body.length, 0, 0, 0, ...body, ...(body.length % 2 === 1 ? [0] : [])], inside = [...part('VP8X', [0x0c, 0, 0, 0, 0, 0, 0, 0, 0, 0]), ...part('VP8L', [1, 2, 3]), ...part('EXIF', latin(secret)), ...part('XMP ', latin(secret))]
  const webp = withoutMetadata(Uint8Array.from([...latin('RIFF'), inside.length + 4, 0, 0, 0, ...latin('WEBP'), ...inside]))
  expect(says(webp)).not.toContain(secret)
  expect([webp?.[4], webp?.[20]]).toEqual([(webp?.length ?? 0) - 8, 0])
  const emf = new Uint8Array(140), view = new DataView(emf.buffer)
  for (const [at, value] of [[0, 1], [4, 140], [40, 0x464d4520], [60, secret.length], [64, 108]] as const) view.setUint32(at, value, true)
  Array.from(secret).forEach((c, i) => { view.setUint16(108 + i * 2, c.charCodeAt(0), true) })
  expect(says(withoutMetadata(emf)).replaceAll('\0', '')).not.toContain(secret)
  const svg = withoutMetadata(bytesOfText(`<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" onload="${secret}"><!--${secret}--><title>${secret}</title><metadata>${secret}</metadata><script>${secret}</script><image xlink:href="https://${secret}.test/a.png"/><rect width="4" height="5"/></svg>`))
  expect(svg === undefined ? '' : textOfBytes(svg)).toContain('<rect width="4" height="5"/>')
  expect(says(svg)).not.toContain(secret)
})
it('P08 does not pass on a picture whose inside it cannot follow', () => {
  for (const bad of [Uint8Array.from([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 255, 0, ...latin('IDAT')]), photo(1).subarray(0, 40), Uint8Array.from([...latin('GIF89a'), 1, 0, 1, 0, 0, 0, 0, 0x21, 0xfe, 200]), bytesOfText('<svg><g></svg>'), new Uint8Array([1, 2, 3])]) expect(withoutMetadata(bad)).toBeUndefined()
})
