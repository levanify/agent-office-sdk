import { Effect } from 'effect'
import { Lifetime } from './lifetime.ts'
import { notDone, type Asked, type NotDone } from './page-runner.ts'

export interface MovieFrames {
  readonly at: (ms: number) => Asked<CanvasImageSource>
  readonly close: () => void
}
const patience = 12_000
const unreadable = (): Asked<never> => notDone('A movie on a slide cannot be read by this browser')
const reached = (video: HTMLVideoElement, event: 'loadeddata' | 'seeked', begin: () => void): Asked<void> =>
  Effect.callback<void, NotDone>((resume) => {
    const wait = new Lifetime()
    const settle = (end: Asked<void>) => () => {
      wait.close()
      resume(end)
    }
    wait.listen<HTMLVideoElementEventMap, 'loadeddata' | 'seeked'>(video, event, settle(Effect.void))
    wait.listen<HTMLVideoElementEventMap, 'error'>(video, 'error', settle(unreadable()))
    begin()
    return Effect.sync(wait.close)
  }).pipe(Effect.timeoutOrElse({ duration: patience, orElse: unreadable }))

export function movieFrames(bytes: Uint8Array): Asked<MovieFrames> {
  return Effect.suspend(() => {
    const video = document.createElement('video'),
      url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: 'video/mp4' }))
    const close = (): void => {
      video.removeAttribute('src')
      video.load()
      URL.revokeObjectURL(url)
    }
    video.muted = true
    video.playsInline = true
    video.preload = 'auto'
    const opened = reached(video, 'loadeddata', () => {
      video.src = url
    })
    return Effect.map(
      Effect.onError(opened, () => Effect.sync(close)),
      (): MovieFrames => {
        let shown = video.currentTime
        const at = (ms: number): Asked<CanvasImageSource> =>
          Effect.suspend(() => {
            const time = Math.min(ms / 1000, Math.max(0, video.duration - 0.001))
            if (time === shown) return Effect.succeed(video)
            const moved = reached(video, 'seeked', () => {
              video.currentTime = time
            })
            return Effect.map(moved, () => {
              shown = time
              return video
            })
          })
        return { at, close }
      },
    )
  })
}
