import { Effect } from 'effect'
import { Lifetime } from './lifetime.ts'
import { asked, notDone, type Asked, type NotDone } from './page-runner.ts'

const patience = 12_000,
  mostLooks = 100
const noPoster = (): Asked<never> => notDone('This movie needs a poster image')
const firstFrame = (video: HTMLVideoElement, url: string): Asked<void> =>
  Effect.callback<void, NotDone>((resume) => {
    const wait = new Lifetime()
    const settle = (end: Asked<void>) => () => {
      wait.close()
      resume(end)
    }
    wait.listen<HTMLVideoElementEventMap, 'error'>(video, 'error', settle(noPoster()))
    wait.listen<HTMLVideoElementEventMap, 'loadeddata'>(video, 'loadeddata', () => {
      video.currentTime = 0
    })
    wait.listen<HTMLVideoElementEventMap, 'seeked'>(video, 'seeked', settle(Effect.void))
    video.src = url
    return Effect.sync(wait.close)
  }).pipe(Effect.timeoutOrElse({ duration: patience, orElse: noPoster }))

function drawn(video: HTMLVideoElement, url: string) {
  return Effect.gen(function* () {
    video.muted = true
    video.playsInline = true
    yield* firstFrame(video, url)
    const scale = Math.min(1, 1280 / video.videoWidth, 720 / video.videoHeight)
    const frame = new OffscreenCanvas(
      Math.max(1, Math.round(scale * video.videoWidth)),
      Math.max(1, Math.round(scale * video.videoHeight)),
    )
    const context = frame.getContext('2d')
    if (context === null) return yield* notDone('Cannot capture the first frame')
    const isDrawn = (): boolean => {
      context.drawImage(video, 0, 0, frame.width, frame.height)
      return context.getImageData(0, 0, 1, 1).data[3] === 255
    }
    for (let looks = 0; !isDrawn() && looks < mostLooks; looks++) yield* Effect.sleep(50)
    if (video.readyState < HTMLMediaElement.HAVE_CURRENT_DATA) return yield* noPoster()
    const image = yield* asked(() => frame.convertToBlob({ type: 'image/png' }))
    return new Uint8Array(yield* asked(() => image.arrayBuffer()))
  })
}

export const videoPoster = (file: File): Asked<Uint8Array> =>
  Effect.acquireUseRelease(
    Effect.sync(() => ({ video: document.createElement('video'), url: URL.createObjectURL(file) })),
    ({ video, url }) => drawn(video, url),
    ({ video, url }) =>
      Effect.sync(() => {
        video.removeAttribute('src')
        video.load()
        URL.revokeObjectURL(url)
      }),
  )
