import { Lifetime, type Stop } from './lifetime.ts'
import { asked, beginWith } from './page-runner.ts'

interface Playback {
  readonly startMs: number
  readonly endMs: number
  readonly fadeInMs: number
  readonly fadeOutMs: number
  readonly bookmarks: readonly { readonly name: string; readonly atMs: number }[]
  readonly playback: 'click' | 'automatic'
  readonly format: string
}
interface Progress {
  readonly playing: boolean
  readonly time: number
  readonly cue: string
  readonly message: string
}
export function mediaPlayer(bytes: Uint8Array, clip: Playback, update: (progress: Progress) => void) {
  const { startMs, endMs, fadeInMs, fadeOutMs } = clip
  let active: HTMLMediaElement | undefined
  let cursor = startMs - 1,
    cue = '',
    message = ''
  const progress = (media: HTMLMediaElement, time: number) => {
    const up = fadeInMs === 0 ? 1 : (time - startMs) / fadeInMs
    const down = fadeOutMs === 0 ? 1 : (endMs - time) / fadeOutMs
    media.volume = Math.max(0, Math.min(1, up, down))
    update({ playing: !media.paused, time, cue, message })
  }
  const seek = (time: number) => {
    if (active === undefined) return
    const to = Math.max(startMs, Math.min(endMs, time))
    cursor = to - 1
    cue = ''
    if (to === endMs) active.pause()
    active.currentTime = to / 1000
    progress(active, to)
  }
  const toggle = () => {
    const media = active
    if (media === undefined) return
    if (!media.paused) {
      media.pause()
      return
    }
    if (media.currentTime * 1000 < startMs || Math.round(media.currentTime * 1000) >= endMs) seek(startMs)
    message = ''
    const report = () => {
      if (active !== media || !media.paused) return
      message = 'Press play to start this clip.'
      progress(media, Math.round(media.currentTime * 1000))
    }
    beginWith(
      asked(() => media.play()),
      () => undefined,
      report,
    )
  }
  const mount = (media: HTMLMediaElement | null): Stop | undefined => {
    if (media === null) return undefined
    const life = new Lifetime()
    const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: clip.format }))
    active = media
    let frame: Stop | undefined
    const tick = () => {
      const time = Math.max(startMs, Math.min(endMs, Math.round(media.currentTime * 1000)))
      if (!media.seeking && time > cursor) {
        const reached = clip.bookmarks.filter((b) => b.atMs > cursor && b.atMs <= time)
        if (reached.length > 0) cue = reached.map((b) => b.name).join(', ')
        cursor = time
      }
      if (!media.seeking && time === endMs && (!media.paused || media.currentTime * 1000 > endMs)) {
        media.pause()
        media.currentTime = endMs / 1000
      }
      progress(media, time)
    }
    const next = () => {
      tick()
      if (!media.paused) frame = life.frame(next)
    }
    life.listen<HTMLMediaElementEventMap, 'loadedmetadata'>(media, 'loadedmetadata', () => {
      seek(startMs)
      if (clip.playback === 'automatic') toggle()
    })
    life.listen<HTMLMediaElementEventMap, 'play'>(media, 'play', () => {
      frame?.()
      next()
    })
    life.listen<HTMLMediaElementEventMap, 'timeupdate'>(media, 'timeupdate', tick)
    life.listen<HTMLMediaElementEventMap, 'pause'>(media, 'pause', () => {
      frame?.()
      tick()
    })
    life.listen<HTMLMediaElementEventMap, 'error'>(media, 'error', () => {
      message = 'This browser could not play the clip.'
      progress(media, startMs)
    })
    media.src = url + '#t=' + startMs / 1000 + ',' + endMs / 1000
    return () => {
      life.close()
      active = undefined
      media.pause()
      media.removeAttribute('src')
      media.load()
      URL.revokeObjectURL(url)
    }
  }
  return { mount, toggle, seek }
}
