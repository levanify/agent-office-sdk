import { afterEach, expect, it, vi } from 'vitest'
import { narration } from './narration.ts'

afterEach(() => {
  vi.useRealTimers()
  vi.unstubAllGlobals()
})

async function preparing(never: 'stops' | 'decodes') {
  const steps: string[] = []
  class Recorder {
    readonly #told = new EventTarget()
    #state = 'inactive'
    readonly addEventListener = this.#told.addEventListener.bind(this.#told)
    readonly removeEventListener = this.#told.removeEventListener.bind(this.#told)
    get state(): string {
      return this.#state
    }
    start(): void {
      this.#state = 'recording'
    }
    stop(): void {
      this.#state = 'inactive'
      if (never === 'decodes') this.#told.dispatchEvent(new Event('stop'))
    }
  }
  class Sound {
    readonly decodeAudioData = (): Promise<never> => new Promise(() => undefined)
  }
  const track = Object.assign(new EventTarget(), { stop: () => undefined }),
    stream = { getTracks: () => [track] }
  vi.stubGlobal('MediaRecorder', Recorder)
  vi.stubGlobal('OfflineAudioContext', Sound)
  vi.stubGlobal('navigator', { mediaDevices: { getUserMedia: () => Promise.resolve(stream) } })
  vi.useFakeTimers()
  const recording = narration(({ step }) => {
    steps.push(step)
  })
  recording.start(false)
  await vi.advanceTimersByTimeAsync(100)
  recording.stop()
  return steps
}

async function gives(never: 'stops' | 'decodes') {
  const steps = await preparing(never)
  await vi.advanceTimersByTimeAsync(29_999)
  expect(steps).toEqual(['requesting', 'recording', 'preparing'])
  await vi.advanceTimersByTimeAsync(1)
  return steps
}
const givenUp = ['requesting', 'recording', 'preparing', 'unavailable']

it('D12 says after half a minute that there is no recording when it never stops [cap:SL-45]', async () => {
  expect(await gives('stops')).toEqual(givenUp)
})
it('D12 says after half a minute that there is no recording when it never decodes [cap:SL-45]', async () => {
  expect(await gives('decodes')).toEqual(givenUp)
})
