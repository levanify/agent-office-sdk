import { movieFile, type MovieSample } from '../../movie/mp4-file.ts'
import type { Lifetime } from './lifetime.ts'
import { bytesOf, encodedSound, soundWrites, type MovieSound } from './movie-sound.ts'

export interface MovieRequest {
  readonly width: number
  readonly height: number
  readonly framesPerSecond: number
  readonly durationMs: number
  readonly sounds: readonly MovieSound[]
  readonly paint: (context: OffscreenCanvasRenderingContext2D, ms: number) => Promise<void> | void
  readonly progress: (share: number) => void
  readonly life: Lifetime
}
const waiting = 8,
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
export async function writesMovies(
  size: Pick<MovieRequest, 'width' | 'height' | 'framesPerSecond'>,
  sound: boolean,
): Promise<boolean> {
  if (typeof VideoEncoder === 'undefined') return false
  const pictures = await VideoEncoder.isConfigSupported(settingsFor(size))
  return pictures.supported === true && (!sound || (await soundWrites()))
}
export const rested = (life: Lifetime, milliseconds: number): Promise<void> =>
  new Promise((resolve) => {
    const done = life.until(resolve)
    life.after(milliseconds, done)
  })

export async function writtenMovie(request: MovieRequest): Promise<Uint8Array | undefined> {
  const { width, height, framesPerSecond, durationMs, sounds, paint, progress, life } = request,
    count = Math.max(1, Math.round((durationMs * framesPerSecond) / 1000)),
    canvas = new OffscreenCanvas(width, height),
    context = canvas.getContext('2d', { alpha: false }),
    samples: MovieSample[] = [],
    problems: DOMException[] = []
  if (context === null) throw new Error('This browser has no room for a canvas')
  let described: Uint8Array | undefined,
    size = 0
  const encoder = new VideoEncoder({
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
  })
  const working = (): boolean => problems.length === 0 && life.open
  try {
    encoder.configure(settingsFor(request))
    for (let n = 0; n < count && working(); n++) {
      if (size > largest) throw new Error('It is larger than 1 GB. Choose fewer lines or frames a second')
      await paint(context, (n * 1000) / framesPerSecond)
      const frame = new VideoFrame(canvas, {
        timestamp: Math.round((n * 1_000_000) / framesPerSecond),
        duration: Math.round(1_000_000 / framesPerSecond),
      })
      encoder.encode(frame, { keyFrame: n % (framesPerSecond * 2) === 0 })
      frame.close()
      while (encoder.encodeQueueSize > waiting && working()) await rested(life, 4)
      if (n % 5 === 0) {
        progress(n / count)
        await rested(life, 4)
      }
    }
    if (working()) await encoder.flush()
  } finally {
    if (encoder.state !== 'closed') encoder.close()
  }
  const [problem] = problems
  if (problem !== undefined) throw problem
  if (!working()) return undefined
  if (described === undefined || samples.length !== count || samples.some((s, i) => s.at !== i))
    throw new Error('This browser did not write every frame')
  const sound = sounds.length === 0 ? undefined : await encodedSound(sounds, (count * 1000) / framesPerSecond, life)
  if (!working()) return undefined
  progress(1)
  return movieFile({
    pictures: { samples, length: count, settings: described, width, height },
    pictureScale: framesPerSecond,
    sound,
  })
}
