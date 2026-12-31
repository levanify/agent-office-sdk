import { Effect } from 'effect'
import { movieFile, type MovieSample } from '../../movie/mp4-file.ts'
import { bytesOf, encodedSound, soundWrites, type MovieSound } from './movie-sound.ts'
import { asked, notDone, type Asked } from './page-runner.ts'

export interface MovieRequest {
  readonly width: number
  readonly height: number
  readonly framesPerSecond: number
  readonly durationMs: number
  readonly sounds: readonly MovieSound[]
  readonly paint: (context: OffscreenCanvasRenderingContext2D, ms: number) => Asked<void>
  readonly progress: (share: number) => void
}
const waiting = 8,
  pause = 4,
  largest = 1_000_000_000
const settingsFor = ({
  width,
  height,
  framesPerSecond,
}: Pick<MovieRequest, 'width' | 'height' | 'framesPerSecond'>): VideoEncoderConfig => ({
  codec: 'avc1.42E033',
  width,
  height,
  framerate: framesPerSecond,
  bitrate: Math.round(width * height * framesPerSecond * 0.12),
  avc: { format: 'avc' },
})
export function writesMovies(
  size: Pick<MovieRequest, 'width' | 'height' | 'framesPerSecond'>,
  sound: boolean,
): Asked<boolean> {
  if (typeof VideoEncoder === 'undefined') return Effect.succeed(false)
  return Effect.flatMap(
    asked(() => VideoEncoder.isConfigSupported(settingsFor(size))),
    ({ supported }) => (supported === true && sound ? soundWrites() : Effect.succeed(supported === true)),
  )
}

export function writtenMovie(request: MovieRequest) {
  return Effect.gen(function* () {
    const { width, height, framesPerSecond, durationMs, sounds, paint, progress } = request,
      count = Math.max(1, Math.round((durationMs * framesPerSecond) / 1000)),
      canvas = new OffscreenCanvas(width, height),
      context = canvas.getContext('2d', { alpha: false }),
      samples: MovieSample[] = [],
      problems: DOMException[] = []
    if (context === null) return yield* notDone('This browser has no room for a canvas')
    let described: Uint8Array | undefined,
      size = 0
    const opened = Effect.sync(
      () =>
        new VideoEncoder({
          output: (chunk, about) => {
            const bytes = new Uint8Array(chunk.byteLength)
            chunk.copyTo(bytes)
            size += bytes.length
            samples.push({
              bytes,
              at: Math.round((chunk.timestamp * framesPerSecond) / 1_000_000),
              key: chunk.type === 'key',
            })
            described ??= bytesOf(about?.decoderConfig?.description)
          },
          error: (error) => {
            problems.push(error)
          },
        }),
    )
    const working = (): boolean => problems.length === 0
    const filmed = Effect.fnUntraced(function* (encoder: VideoEncoder) {
      encoder.configure(settingsFor(request))
      for (let n = 0; n < count && working(); n++) {
        if (size > largest) return yield* notDone('It is larger than 1 GB. Choose fewer lines or frames a second')
        yield* paint(context, (n * 1000) / framesPerSecond)
        const frame = new VideoFrame(canvas, {
          timestamp: Math.round((n * 1_000_000) / framesPerSecond),
          duration: Math.round(1_000_000 / framesPerSecond),
        })
        encoder.encode(frame, { keyFrame: n % (framesPerSecond * 2) === 0 })
        frame.close()
        while (encoder.encodeQueueSize > waiting && working()) yield* Effect.sleep(pause)
        if (n % 5 === 0) {
          progress(n / count)
          yield* Effect.sleep(pause)
        }
      }
      if (working()) yield* asked(() => encoder.flush())
    })
    yield* Effect.acquireUseRelease(opened, filmed, (encoder) =>
      Effect.sync(() => {
        if (encoder.state !== 'closed') encoder.close()
      }),
    )
    const [problem] = problems
    if (problem !== undefined) return yield* notDone(problem.message, problem)
    if (described === undefined || samples.length !== count || samples.some((s, i) => s.at !== i))
      return yield* notDone('This browser did not write every frame')
    const sound = sounds.length === 0 ? undefined : yield* encodedSound(sounds, (count * 1000) / framesPerSecond)
    progress(1)
    return movieFile({
      pictures: { samples, length: count, settings: described, width, height },
      pictureScale: framesPerSecond,
      sound,
    })
  })
}
