import { Effect } from 'effect'
import type { MovieSample, SoundTrack } from '../../movie/mp4-file.ts'
import { asked, notDone, type Asked } from './page-runner.ts'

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
export const soundWrites = (): Asked<boolean> =>
  typeof AudioEncoder === 'undefined' || typeof AudioDecoder === 'undefined'
    ? Effect.succeed(false)
    : Effect.map(
        asked(() => AudioEncoder.isConfigSupported(settings)),
        ({ supported }) => supported === true,
      )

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
const closing = (codec: AudioEncoder | AudioDecoder) =>
  Effect.sync(() => {
    if (codec.state !== 'closed') codec.close()
  })
function written(feed: (encode: Encode, working: () => boolean) => Asked<void>) {
  return Effect.gen(function* () {
    const samples: MovieSample[] = [],
      problems: DOMException[] = []
    let described: Uint8Array | undefined
    const working = (): boolean => problems.length === 0
    const opened = Effect.sync(
      () =>
        new AudioEncoder({
          output: (chunk, about) => {
            const bytes = new Uint8Array(chunk.byteLength)
            chunk.copyTo(bytes)
            samples.push({ bytes, at: Math.round((chunk.timestamp * rate) / 1_000_000), key: true })
            described ??= bytesOf(about?.decoderConfig?.description)
          },
          error: (error) => {
            problems.push(error)
          },
        }),
    )
    const fed = Effect.fnUntraced(function* (encoder: AudioEncoder) {
      encoder.configure(settings)
      yield* feed((first, frames, data) => {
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
      if (working()) yield* asked(() => encoder.flush())
    })
    yield* Effect.acquireUseRelease(opened, fed, closing)
    const [problem] = problems
    if (problem !== undefined) return yield* notDone(problem.message, problem)
    if (described === undefined) return yield* notDone('This browser did not describe its sound')
    const track: Written = { samples, described }
    return track
  })
}
function framesBefore() {
  return Effect.gen(function* () {
    const click = rate / 5,
      data = new Float32Array(click * 2 * channels)
    for (let c = 0; c < channels; c++) data[c * click * 2 + click] = 1
    const probe = yield* written((encode) =>
      Effect.sync(() => {
        encode(0, click * 2, data)
      }),
    )
    const problems: DOMException[] = []
    let count = 0,
      loudest = 0,
      found = 0
    const opened = Effect.sync(
      () =>
        new AudioDecoder({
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
        }),
    )
    const heard = (decoder: AudioDecoder): Asked<void> =>
      asked(() => {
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
        return decoder.flush()
      })
    yield* Effect.acquireUseRelease(opened, heard, closing)
    const [problem] = problems
    if (problem !== undefined) return yield* notDone(problem.message, problem)
    const before = found - click
    if (loudest === 0 || before < 0)
      return yield* notDone('This browser writes sound that does not line up with pictures')
    return before
  })
}
const decodedIn = (reading: OfflineAudioContext, sound: MovieSound): Asked<Decoded> =>
  Effect.matchEffect(
    asked(() => reading.decodeAudioData(new Uint8Array(sound.bytes).buffer)),
    {
      onFailure: ({ cause }) => notDone('A sound on a slide cannot be read by this browser', cause),
      onSuccess: (buffer) => Effect.succeed({ sound, buffer }),
    },
  )
export function encodedSound(sounds: readonly MovieSound[], durationMs: number) {
  return Effect.gen(function* () {
    const reading = new OfflineAudioContext(channels, 1, rate),
      decoded = yield* Effect.forEach(sounds, (sound) => decodedIn(reading, sound))
    if (decoded.length === 0) return undefined
    const length = Math.round((durationMs * rate) / 1000),
      before = yield* framesBefore()
    const mix = Effect.fnUntraced(function* (encode: Encode, working: () => boolean) {
      for (let fromMs = 0; fromMs < durationMs && working(); fromMs += windowMs) {
        const toMs = Math.min(durationMs, fromMs + windowMs),
          first = Math.round((fromMs * rate) / 1000),
          frames = Math.round((toMs * rate) / 1000) - first
        if (frames < 1) break
        const context = new OfflineAudioContext(channels, frames, rate)
        for (const one of decoded) played(context, one, fromMs, toMs)
        const mixed = yield* asked(() => context.startRendering()),
          data = new Float32Array(frames * channels)
        for (let c = 0; c < channels; c++) data.set(mixed.getChannelData(c), c * frames)
        encode(first, frames, data)
      }
      if (before > 0) encode(length, before, new Float32Array(before * channels))
    })
    const made = yield* written(mix),
      samples = made.samples.filter((s) => s.at < before + length)
    const track: SoundTrack = { samples, length: before + length, before, settings: made.described, rate, channels }
    return track
  })
}
export function bytesOf(source: AllowSharedBufferSource | undefined): Uint8Array | undefined {
  if (source === undefined) return undefined
  return ArrayBuffer.isView(source)
    ? new Uint8Array(source.buffer, source.byteOffset, source.byteLength).slice()
    : new Uint8Array(source).slice()
}
