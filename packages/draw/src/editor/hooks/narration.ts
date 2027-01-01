import { Effect } from 'effect'
import { videoPoster } from './video-poster.ts'
import { Lifetime, type Stop } from './lifetime.ts'
import { asked, beginWith, notDone, type Asked } from './page-runner.ts'

export type Recording =
  | { readonly step: 'idle' | 'requesting' | 'preparing' | 'unavailable' | 'cannot film' | 'attaching' }
  | { readonly step: 'recording'; readonly seconds: number }
  | { readonly step: 'review'; readonly url: string; readonly file: File }

function speech(sound: AudioBuffer): File | undefined {
  const samples = sound.getChannelData(0)
  if (samples.length === 0 || samples.length > 24000000) return undefined
  const bytes = new Uint8Array(44 + samples.length * 2)
  const view = new DataView(bytes.buffer)
  const text = new TextEncoder()
  bytes.set(text.encode('RIFF'), 0)
  view.setUint32(4, bytes.length - 8, true)
  bytes.set(text.encode('WAVEfmt '), 8)
  view.setUint32(16, 16, true)
  view.setUint16(20, 1, true)
  view.setUint16(22, 1, true)
  view.setUint32(24, sound.sampleRate, true)
  view.setUint32(28, 2 * sound.sampleRate, true)
  view.setUint16(32, 2, true)
  view.setUint16(34, 16, true)
  bytes.set(text.encode('data'), 36)
  view.setUint32(40, bytes.length - 44, true)
  for (let i = 0; i < samples.length; i++) {
    const value = Math.max(-1, Math.min(1, samples[i] ?? 0))
    view.setInt16(44 + i * 2, Math.round(value * 32767), true)
  }
  return new File([bytes], 'Narration.wav', { type: 'audio/wav' })
}
const cameraFormat = 'video/mp4;codecs=avc1.42001E,mp4a.40.2'
function reviewable(chunks: readonly Blob[], camera: boolean) {
  return Effect.gen(function* () {
    const encoded = new Blob([...chunks])
    const file = camera
      ? new File([encoded], 'Narration.mp4', { type: 'video/mp4' })
      : speech(
          yield* asked(async () => new OfflineAudioContext(1, 1, 48000).decodeAudioData(await encoded.arrayBuffer())),
        )
    if (file === undefined || file.size === 0 || file.size > 50 * 1024 * 1024)
      return yield* notDone('Recording does not fit')
    return file
  })
}
const longestPreparing = 30_000
const release = (stream: MediaStream): void => {
  for (const track of stream.getTracks()) track.stop()
}
export function narration(update: (state: Recording) => void) {
  let current: Lifetime | undefined
  let stop: (() => void) | undefined
  const close = () => {
    current?.close()
    current = undefined
    stop = undefined
  }
  const discard = () => {
    close()
    update({ step: 'idle' })
  }
  const mount = (node: HTMLDivElement): Stop => {
    const host = node.ownerDocument.defaultView
    const active = new Lifetime()
    if (host !== null) active.listen<WindowEventMap, 'pagehide'>(host, 'pagehide', discard)
    active.until(close)
    return active.close
  }
  const start = (camera: boolean) => {
    if (current !== undefined) return
    const life = new Lifetime()
    current = life
    const report = () => {
      if (!life.open) return
      close()
      update({ step: 'unavailable' })
    }
    const heard = (): Promise<MediaStream> =>
      navigator.mediaDevices.getUserMedia({ audio: true, video: camera }).then((stream) => {
        if (!life.open) release(stream)
        return stream
      })
    const record = (stream: MediaStream): void => {
      const free = life.until(() => release(stream))
      const recorder = new MediaRecorder(
        stream,
        camera ? { mimeType: cameraFormat, videoBitsPerSecond: 900000, audioBitsPerSecond: 96000 } : {},
      )
      const chunks: Blob[] = []
      let isLate: Stop | undefined
      const review = (file: File): void => {
        isLate?.()
        const url = URL.createObjectURL(file)
        life.until(() => URL.revokeObjectURL(url))
        update({ step: 'review', url, file })
      }
      life.until(() => {
        if (recorder.state !== 'inactive') recorder.stop()
      })
      life.listen<MediaRecorderEventMap, 'dataavailable'>(recorder, 'dataavailable', (e) => {
        if (e.data.size > 0) chunks.push(e.data)
      })
      life.listen<MediaRecorderEventMap, 'error'>(recorder, 'error', report)
      life.listen<MediaRecorderEventMap, 'stop'>(recorder, 'stop', () => {
        free()
        beginWith(reviewable(chunks, camera), review, report, life)
      })
      for (const track of stream.getTracks()) life.listen<MediaStreamTrackEventMap, 'ended'>(track, 'ended', report)
      recorder.start()
      const startTime = performance.now()
      update({ step: 'recording', seconds: 0 })
      const timer = life.every(200, () => {
        const seconds = Math.floor((performance.now() - startTime) / 1000)
        if (seconds >= 300) stop?.()
        else update({ step: 'recording', seconds })
      })
      stop = () => {
        stop = undefined
        timer()
        update({ step: 'preparing' })
        isLate = life.after(longestPreparing, report)
        if (recorder.state !== 'inactive') recorder.stop()
        free()
      }
    }
    update({ step: 'requesting' })
    if (typeof MediaRecorder === 'undefined' || typeof OfflineAudioContext === 'undefined') report()
    else if (camera && !MediaRecorder.isTypeSupported(cameraFormat)) {
      close()
      update({ step: 'cannot film' })
    } else beginWith(Effect.map(asked(heard), record), () => undefined, report, life)
  }
  const attach = (
    file: File,
    send: (file: File) => Asked<string>,
    apply: (upload: string, poster: string | undefined) => void,
  ): Asked<void> =>
    Effect.gen(function* () {
      const life = current
      if (life === undefined) return
      const isCurrent = () => life === current
      const frame = file.type === 'video/mp4' ? yield* videoPoster(file) : undefined
      if (!isCurrent()) return
      const poster =
        frame === undefined
          ? undefined
          : yield* send(new File([new Uint8Array(frame)], 'Frame.png', { type: 'image/png' }))
      if (!isCurrent()) return
      const upload = yield* send(file)
      if (!isCurrent()) return
      apply(upload, poster)
      discard()
    })
  return { start, stop: () => stop?.(), discard, mount, attach }
}
