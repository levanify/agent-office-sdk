import { movieFile, type MovieTracks } from '@office/draw'
import { expect, it } from 'vitest'
import { movieHasSound, movieInfo } from './movie.ts'

const settings = Uint8Array.of(1, 0x42, 0xe0, 0x1f, 0xff, 0xe1, 0, 0)
const samples = (count: number, step: number, size: number) =>
  Array.from({ length: count }, (_, i) => ({
    bytes: new Uint8Array(size + (i % 3)).fill(i),
    at: i * step,
    key: i % 5 === 0,
  }))
const pictures = { samples: samples(45, 1, 7), length: 45, settings, width: 320, height: 180 }
const sound = {
  samples: samples(94, 1024, 3).map((s) => ({ ...s, key: true })),
  length: 96_000,
  before: 0,
  settings: Uint8Array.of(0x11, 0x90),
  rate: 48_000,
  channels: 2,
}
const written = (tracks: MovieTracks) => movieFile(tracks)
it('F04 writes a movie file that the reader of imported movies accepts with its size and length [cap:SL-65]', () => {
  expect(movieInfo(written({ pictures, pictureScale: 30, sound: undefined }))).toEqual({
    width: 320,
    height: 180,
    durationMs: 1500,
  })
  const both = written({ pictures, pictureScale: 30, sound })
  expect(movieInfo(both)).toEqual({ width: 320, height: 180, durationMs: 2000 })
  expect(movieInfo(both.subarray(0, -1))).toBeUndefined()
  expect([movieHasSound(both), movieHasSound(written({ pictures, pictureScale: 30, sound: undefined }))]).toEqual([
    true,
    false,
  ])
  expect(written({ pictures, pictureScale: 30, sound })).toEqual(both)
})
it('F04 points every chunk of pictures and sound to its own bytes [cap:SL-65]', () => {
  const file = Buffer.from(written({ pictures, pictureScale: 30, sound })),
    tables = [file.indexOf('stco'), file.lastIndexOf('stco')]
  const offsets = tables.map((at) =>
    Array.from({ length: file.readUInt32BE(at + 8) }, (_, i) => file.readUInt32BE(at + 12 + 4 * i)),
  )
  expect(offsets.map((o) => o.length)).toEqual([2, 2])
  const firsts = [
    [pictures.samples[0], pictures.samples[30]],
    [sound.samples[0], sound.samples[47]],
  ]
  for (const [track, chunks] of offsets.entries())
    for (const [chunk, at] of chunks.entries()) {
      const expected = firsts[track]?.[chunk]?.bytes ?? new Uint8Array()
      expect(new Uint8Array(file.subarray(at, at + expected.length))).toEqual(expected)
    }
})
it('F04 writes thirty minutes at sixty frames a second [cap:SL-65]', () => {
  const minutes = 30,
    long = { ...pictures, samples: samples(minutes * 3600, 1, 2), length: minutes * 3600 },
    heard = { ...sound, samples: samples(84_375, 1024, 2), length: minutes * 60 * 48_000 }
  expect(movieInfo(written({ pictures: long, pictureScale: 60, sound: heard }))).toEqual({
    width: 320,
    height: 180,
    durationMs: minutes * 60_000,
  })
})
it('F04 marks the silence that a sound encoder writes first, so that players skip it [cap:SL-65]', () => {
  const late = written({ pictures, pictureScale: 30, sound: { ...sound, before: 2112, length: 74_112 } }),
    file = Buffer.from(late),
    at = file.indexOf('elst')
  expect(movieInfo(late)).toEqual({ width: 320, height: 180, durationMs: 1500 })
  expect(Array.from({ length: 5 }, (_, i) => file.readUInt32BE(at + 4 + 4 * i))).toEqual([0, 1, 1500, 2112, 0x10000])
  expect(file.lastIndexOf('elst')).toBe(at)
  expect(Buffer.from(written({ pictures, pictureScale: 30, sound })).indexOf('elst')).toBe(-1)
})
