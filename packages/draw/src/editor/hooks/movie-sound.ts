import type { MovieSample, SoundTrack } from '../../movie/mp4-file.ts'
import type { Lifetime } from './lifetime.ts'

export interface MovieSound {
  readonly bytes: Uint8Array
  readonly atMs: number
  readonly lastsMs: number
  readonly startMs: number
  readonly endMs: number
  readonly fadeInMs: number
  readonly fadeOutMs: number
}
const rate = 48_000,
  channels = 2,
  bitrate = 160_000,
  windowMs = 10_000
export const soundCodec = 'mp4a.40.2'
const settings = { codec: soundCodec, sampleRate: rate, numberOfChannels: channels, bitrate } as const
export const soundWrites = async (): Promise<boolean> =>
  typeof AudioEncoder !== 'undefined' &&
  typeof AudioDecoder !== 'undefined' &&
  (await AudioEncoder.isConfigSupported(settings)).supported === true

interface Decoded {
  readonly sound: MovieSound
  readonly buffer: AudioBuffer
}
const levelAt = ({ startMs, endMs, fadeInMs, fadeOutMs }: MovieSound, ms: number): number =>
  Math.max(
    0,
    Math.min(1, fadeInMs === 0 ? 1 : (ms - startMs) / fadeInMs, fadeOutMs === 0 ? 1 : (endMs - ms) / fadeOutMs),
  )
function played(context: OfflineAudioContext, { sound, buffer }: Decoded, fromMs: number, toMs: number): void {
  const { atMs, lastsMs, startMs, endMs, fadeInMs, fadeOutMs } = sound,
    begin = Math.max(fromMs, atMs),
    end = Math.min(toMs, atMs + Math.min(lastsMs, endMs - startMs))
  if (end <= begin) return
  const source = context.createBufferSource(),
    level = context.createGain(),
    inClip = (ms: number) => ms - atMs + startMs,
    seconds = (ms: number) => (ms - fromMs) / 1000
  source.buffer = buffer
  source.connect(level).connect(context.destination)
  level.gain.setValueAtTime(levelAt(sound, inClip(begin)), seconds(begin))
  const turns = [startMs + fadeInMs, endMs - fadeOutMs, inClip(end)]
  for (const turn of turns.sort((a, b) => a - b)) {
    const at = turn - startMs + atMs
    if (at > begin && at <= end) level.gain.linearRampToValueAtTime(levelAt(sound, turn), seconds(at))
  }
  source.start(seconds(begin), inClip(begin) / 1000, (end - begin) / 1000)
}
interface Written {
  readonly samples: readonly MovieSample[]
  readonly described: Uint8Array
}
type Encode = (first: number, frames: number, data: Float32Array<ArrayBuffer>) => void
async function written(
  life: Lifetime,
  feed: (encode: Encode, working: () => boolean) => Promise<void> | void,
): Promise<Written | undefined> {
  const samples: MovieSample[] = [],
    problems: DOMException[] = []
  let described: Uint8Array | undefined
  const encoder = new AudioEncoder({
    output: (chunk, about) => {
      const bytes = new Uint8Array(chunk.byteLength)
      chunk.copyTo(bytes)
      samples.push({ bytes, at: Math.round((chunk.timestamp * rate) / 1_000_000), key: true })
      described ??= bytesOf(about?.decoderConfig?.description)
    },
    error: (error) => {
      problems.push(error)
    },
  })
  const working = (): boolean => problems.length === 0 && life.open
  try {
    encoder.configure(settings)
    await feed((first, frames, data) => {
      const heard = new AudioData({
        format: 'f32-planar',
        sampleRate: rate,
        numberOfFrames: frames,
        numberOfChannels: channels,
        timestamp: Math.round((first * 1_000_000) / rate),
        data,
      })
      encoder.encode(heard)
      heard.close()
    }, working)
    if (working()) await encoder.flush()
  } finally {
    if (encoder.state !== 'closed') encoder.close()
  }
  const [problem] = problems
  if (problem !== undefined) throw problem
  if (!working()) return undefined
  if (described === undefined) throw new Error('This browser did not describe its sound')
  return { samples, described }
}
async function framesBefore(life: Lifetime): Promise<number | undefined> {
  const click = rate / 5,
    data = new Float32Array(click * 2 * channels)
  for (let c = 0; c < channels; c++) data[c * click * 2 + click] = 1
  const probe = await written(life, (encode) => {
    encode(0, click * 2, data)
  })
  if (probe === undefined) return undefined
  const problems: DOMException[] = []
  let count = 0,
    loudest = 0,
    found = 0
  const decoder = new AudioDecoder({
    output: (heard) => {
      const plane = new Float32Array(heard.numberOfFrames)
      heard.copyTo(plane, { planeIndex: 0, format: 'f32-planar' })
      heard.close()
      for (const [i, value] of plane.entries())
        if (Math.abs(value) > loudest) {
          loudest = Math.abs(value)
          found = count + i
        }
      count += plane.length
    },
    error: (error) => {
      problems.push(error)
    },
  })
  try {
    decoder.configure({
      codec: soundCodec,
      sampleRate: rate,
      numberOfChannels: channels,
      description: new Uint8Array(probe.described),
    })
    for (const { bytes, at } of probe.samples)
      decoder.decode(
        new EncodedAudioChunk({
          type: 'key',
          timestamp: Math.round((at * 1_000_000) / rate),
          data: new Uint8Array(bytes),
        }),
      )
    await decoder.flush()
  } finally {
    if (decoder.state !== 'closed') decoder.close()
  }
  const [problem] = problems
  if (problem !== undefined) throw problem
  const before = found - click
  if (loudest === 0 || before < 0) throw new Error('This browser writes sound that does not line up with pictures')
  return before
}
export async function encodedSound(
  sounds: readonly MovieSound[],
  durationMs: number,
  life: Lifetime,
): Promise<SoundTrack | undefined> {
  const reading = new OfflineAudioContext(channels, 1, rate),
    decoded: Decoded[] = []
  for (const sound of sounds) {
    const buffer = await reading.decodeAudioData(new Uint8Array(sound.bytes).buffer).catch((cause: unknown) => {
      throw new Error('A sound on a slide cannot be read by this browser', { cause })
    })
    decoded.push({ sound, buffer })
  }
  if (decoded.length === 0) return undefined
  const length = Math.round((durationMs * rate) / 1000),
    before = await framesBefore(life)
  if (before === undefined) return undefined
  const made = await written(life, async (encode, working) => {
    for (let fromMs = 0; fromMs < durationMs && working(); fromMs += windowMs) {
      const toMs = Math.min(durationMs, fromMs + windowMs),
        first = Math.round((fromMs * rate) / 1000),
        frames = Math.round((toMs * rate) / 1000) - first
      if (frames < 1) break
      const context = new OfflineAudioContext(channels, frames, rate)
      for (const one of decoded) played(context, one, fromMs, toMs)
      const mixed = await context.startRendering(),
        data = new Float32Array(frames * channels)
      for (let c = 0; c < channels; c++) data.set(mixed.getChannelData(c), c * frames)
      encode(first, frames, data)
    }
    if (before > 0) encode(length, before, new Float32Array(before * channels))
  })
  if (made === undefined) return undefined
  const samples = made.samples.filter((s) => s.at < before + length)
  return { samples, length: before + length, before, settings: made.described, rate, channels }
}
export function bytesOf(source: AllowSharedBufferSource | undefined): Uint8Array | undefined {
  if (source === undefined) return undefined
  return ArrayBuffer.isView(source)
    ? new Uint8Array(source.buffer, source.byteOffset, source.byteLength).slice()
    : new Uint8Array(source).slice()
}
