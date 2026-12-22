import { Lifetime, type Stop } from './lifetime.ts'

export type Recording =
  | { readonly step: 'idle' | 'requesting' | 'preparing' | 'unavailable' | 'attaching' }
  | { readonly step: 'recording'; readonly seconds: number }
  | { readonly step: 'review'; readonly url: string; readonly file: File }

async function speech(parts: readonly Blob[]): Promise<File> {
  const encoded = await new Blob([...parts]).arrayBuffer()
  const sound = await new OfflineAudioContext(1, 1, 48000).decodeAudioData(encoded)
  const samples = sound.getChannelData(0)
  if (samples.length === 0 || samples.length > 24000000) throw new Error('The recording does not fit')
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
  const start = () => {
    if (current !== undefined) return
    const life = new Lifetime()
    current = life
    const report = () => {
      if (!life.open) return
      close()
      update({ step: 'unavailable' })
    }
    const open = async () => {
      if (typeof MediaRecorder === 'undefined' || typeof OfflineAudioContext === 'undefined')
        throw new Error('Recording not supported')
      const stream = await navigator.mediaDevices.getUserMedia({ audio: true, video: false })
      if (!life.open) {
        release(stream)
        return
      }
      const free = life.until(() => release(stream))
      const recorder = new MediaRecorder(stream)
      const chunks: Blob[] = []
      const review = async () => {
        const file = await speech(chunks)
        if (!life.open) return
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
        review().catch(report)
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
        if (recorder.state !== 'inactive') recorder.stop()
        free()
      }
    }
    update({ step: 'requesting' })
    open().catch(report)
  }
  const attach = async (file: File, send: (file: File) => Promise<string>, apply: (upload: string) => void) => {
    const life = current
    if (life === undefined) return
    const upload = await send(file)
    if (life.open) {
      apply(upload)
      discard()
    }
  }
  return { start, stop: () => stop?.(), discard, mount, attach }
}
