export interface MovieSample {
  readonly bytes: Uint8Array
  readonly at: number
  readonly key: boolean
}
interface Track {
  readonly samples: readonly MovieSample[]
  readonly length: number
  readonly settings: Uint8Array
}
export interface PictureTrack extends Track {
  readonly width: number
  readonly height: number
}
export interface SoundTrack extends Track {
  readonly before: number
  readonly rate: number
  readonly channels: number
}
export interface MovieTracks {
  readonly pictures: PictureTrack
  readonly pictureScale: number
  readonly sound: SoundTrack | undefined
}
type Field = Uint8Array | readonly number[]
const u16 = (...values: readonly number[]): readonly number[] => values.flatMap((n) => [(n >>> 8) & 255, n & 255])
const u32 = (...values: readonly number[]): readonly number[] =>
  values.flatMap((n) => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255])
const letters = (text: string): readonly number[] => Array.from({ length: text.length }, (_, i) => text.charCodeAt(i))
function joined(parts: readonly Field[]): Uint8Array {
  const bytes = new Uint8Array(parts.reduce((sum, p) => sum + p.length, 0))
  let at = 0
  for (const part of parts) {
    bytes.set(part, at)
    at += part.length
  }
  return bytes
}
function box(name: string, ...inside: readonly Field[]): Uint8Array {
  const body = joined(inside)
  return joined([u32(body.length + 8), letters(name), body])
}
const full = (name: string, flags: number, ...inside: readonly Field[]): Uint8Array => box(name, u32(flags), ...inside)
const zeros = (count: number): readonly number[] => Array.from({ length: count }, () => 0)
const upright = (): readonly number[] => [...u32(0x10000, 0, 0, 0, 0x10000, 0, 0, 0), ...u32(0x40000000)]

function runs(values: readonly number[]): readonly (readonly [count: number, value: number])[] {
  const found: [number, number][] = []
  for (const value of values) {
    const last = found.at(-1)
    if (last?.[1] === value) last[0]++
    else found.push([1, value])
  }
  return found
}
interface Laid {
  readonly chunks: readonly (readonly MovieSample[])[]
  readonly offsets: readonly number[]
}
function inSeconds({ samples }: Track, scale: number): readonly (readonly MovieSample[])[] {
  const seconds = Map.groupBy(samples, ({ at }) => Math.floor(at / scale)),
    count = Math.max(-1, ...seconds.keys()) + 1
  return Array.from({ length: count }, (_, second) => seconds.get(second) ?? [])
}
function sampleTable({ samples, length }: Track, description: Uint8Array, laid: Laid): Uint8Array {
  const lasts = samples.map((s, i) => (samples[i + 1]?.at ?? length) - s.at),
    times = runs(lasts),
    filled = laid.chunks.filter((c) => c.length > 0),
    keys = samples.flatMap((s, i) => (s.key ? [i + 1] : []))
  let chunk = 1
  const groups = runs(filled.map((c) => c.length)).map(([count, size]) => {
    const first = chunk
    chunk += count
    return u32(first, size, 1)
  })
  return box(
    'stbl',
    full('stsd', 0, u32(1), description),
    full('stts', 0, u32(times.length), ...times.map((t) => u32(...t))),
    ...(keys.length === samples.length ? [] : [full('stss', 0, u32(keys.length, ...keys))]),
    full('stsc', 0, u32(groups.length), ...groups),
    full('stsz', 0, u32(0, samples.length), joined(samples.map((s) => u32(s.bytes.length)))),
    full('stco', 0, u32(filled.length, ...laid.offsets)),
  )
}
function descriptor(tag: number, ...inside: readonly Field[]): Uint8Array {
  const body = joined(inside)
  return joined([[tag, 0x80, 0x80, 0x80, body.length], body])
}
const pictureDescription = ({ width, height, settings }: PictureTrack): Uint8Array =>
  box(
    'avc1',
    zeros(6),
    u16(1),
    zeros(16),
    u16(width, height),
    u32(0x480000, 0x480000, 0),
    u16(1),
    zeros(32),
    u16(24, 0xffff),
    box('avcC', settings),
  )
const soundDescription = ({ rate, channels, settings }: SoundTrack): Uint8Array =>
  box(
    'mp4a',
    zeros(6),
    u16(1),
    zeros(8),
    u16(channels, 16, 0, 0),
    u32(rate * 0x10000),
    full(
      'esds',
      0,
      descriptor(
        3,
        u16(0),
        [0],
        descriptor(4, [0x40, 0x15, 0, 0, 0], u32(0, 0), descriptor(5, settings)),
        descriptor(6, [2]),
      ),
    ),
  )
interface About {
  readonly id: number
  readonly kind: 'vide' | 'soun'
  readonly scale: number
  readonly movieLength: number
  readonly before: number
  readonly width: number
  readonly height: number
}
function trackBox(track: Track, about: About, description: Uint8Array, laid: Laid): Uint8Array {
  const { id, kind, scale, movieLength, before, width, height } = about,
    header = kind === 'vide' ? full('vmhd', 1, zeros(8)) : full('smhd', 0, zeros(4))
  return box(
    'trak',
    full(
      'tkhd',
      3,
      u32(0, 0, id, 0, movieLength),
      zeros(8),
      u16(0, 0, kind === 'soun' ? 0x100 : 0, 0),
      upright(),
      u32(width * 0x10000, height * 0x10000),
    ),
    ...(before === 0 ? [] : [box('edts', full('elst', 0, u32(1, movieLength, before, 0x10000)))]),
    box(
      'mdia',
      full('mdhd', 0, u32(0, 0, scale, track.length), u16(0x55c4, 0)),
      full('hdlr', 0, u32(0), letters(kind), zeros(12), letters(kind === 'vide' ? 'Pictures\0' : 'Sound\0')),
      box('minf', header, box('dinf', full('dref', 0, u32(1), full('url ', 1))), sampleTable(track, description, laid)),
    ),
  )
}
const movieScale = 1000
export function movieFile({ pictures, pictureScale, sound }: MovieTracks): Uint8Array {
  const shown = inSeconds(pictures, pictureScale),
    heard = sound === undefined ? [] : inSeconds(sound, sound.rate),
    order = Array.from({ length: Math.max(shown.length, heard.length) }, (_, second) =>
      [shown, heard].map((chunks) => ({ chunks, chunk: chunks[second] ?? [] })),
    )
      .flat()
      .filter(({ chunk }) => chunk.length > 0)
  let end = 0
  const places = order.map(({ chunks, chunk }) => {
    const at = end
    end += chunk.reduce((sum, sample) => sum + sample.bytes.length, 0)
    return { chunks, at }
  })
  const laid = (chunks: Laid['chunks'], start: number): Laid => ({
    chunks,
    offsets: places.flatMap((p) => (p.chunks === chunks ? [start + p.at] : [])),
  })
  const length = (units: number, scale: number): number => Math.round((units * movieScale) / scale),
    pictureLength = length(pictures.length, pictureScale),
    soundLength = sound === undefined ? 0 : length(sound.length - sound.before, sound.rate)
  const head = (start: number): Uint8Array =>
    box(
      'moov',
      full(
        'mvhd',
        0,
        u32(0, 0, movieScale, Math.max(pictureLength, soundLength), 0x10000),
        u16(0x100, 0),
        zeros(8),
        upright(),
        zeros(24),
        u32(3),
      ),
      trackBox(
        pictures,
        {
          id: 1,
          kind: 'vide',
          scale: pictureScale,
          movieLength: pictureLength,
          before: 0,
          width: pictures.width,
          height: pictures.height,
        },
        pictureDescription(pictures),
        laid(shown, start),
      ),
      ...(sound === undefined
        ? []
        : [
            trackBox(
              sound,
              {
                id: 2,
                kind: 'soun',
                scale: sound.rate,
                movieLength: soundLength,
                before: sound.before,
                width: 0,
                height: 0,
              },
              soundDescription(sound),
              laid(heard, start),
            ),
          ]),
    )
  const type = box('ftyp', letters('isom'), u32(0x200), letters('isomiso2avc1mp41'))
  const start = type.length + head(0).length + 8,
    media = order.flatMap(({ chunk }) => chunk.map((s) => s.bytes))
  return joined([type, head(start), u32(end + 8), letters('mdat'), ...media])
}
