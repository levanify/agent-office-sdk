import { Lifetime } from './lifetime.ts'

export interface MovieFrames {
  readonly at: (ms: number) => Promise<CanvasImageSource>
  readonly close: () => void
}
const patience = 12_000
export async function movieFrames(bytes: Uint8Array): Promise<MovieFrames> {
  const life = new Lifetime(),
    video = document.createElement('video'),
    url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: 'video/mp4' }))
  life.until(() => {
    video.removeAttribute('src')
    video.load()
    URL.revokeObjectURL(url)
  })
  const reached = (event: 'loadeddata' | 'seeked', begin: () => void): Promise<void> =>
    new Promise((resolve, reject) => {
      const wait = new Lifetime()
      const settle = (go: () => void) => () => {
        wait.close()
        go()
      }
      const failed = settle(() => {
        reject(new Error('A movie on a slide cannot be read by this browser'))
      })
      wait.listen<HTMLVideoElementEventMap, 'loadeddata' | 'seeked'>(video, event, settle(resolve))
      wait.listen<HTMLVideoElementEventMap, 'error'>(video, 'error', failed)
      wait.after(patience, failed)
      begin()
    })
  video.muted = true
  video.playsInline = true
  video.preload = 'auto'
  try {
    await reached('loadeddata', () => {
      video.src = url
    })
  } catch (error) {
    life.close()
    throw error
  }
  let shown = video.currentTime
  return {
    at: async (ms) => {
      const time = Math.min(ms / 1000, Math.max(0, video.duration - 0.001))
      if (time !== shown)
        await reached('seeked', () => {
          video.currentTime = time
        })
      shown = time
      return video
    },
    close: life.close,
  }
}
