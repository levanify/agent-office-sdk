import type { AudienceMark } from '@office/core'
import { audienceInk } from './audience-ink.ts'
import { Lifetime, type Stop } from './lifetime.ts'

export interface Audience {
  readonly show: (number: number, black: boolean, effect: 'fade' | 'push' | 'wipe' | 'none' | undefined, duration: number, paint: (canvas: HTMLCanvasElement) => Stop) => void
  readonly mark: (mark: AudienceMark) => void
  readonly choose: (tool: 'none' | 'ink' | 'laser') => void
  readonly close: Stop
  readonly now: () => number
  readonly elapsed: () => number
  readonly pause: (on: boolean) => void
}

export function audienceWindow(key: (pressed: string) => void, exited: Stop, report: (error: unknown) => void, aspect: number): Audience | undefined {
  const other = window.open('', '_blank', 'popup,width=1100,height=680')
  if (other === null) return undefined
  other.opener = null
  const life = new Lifetime(), page = other.document, canvas = page.createElement('canvas'), body = page.body
  page.title = 'Audience'
  body.style.cssText = 'margin:0;background:#000;overflow:hidden'
  canvas.style.cssText = 'width:100vw;height:100vh'
  body.append(canvas)
  const ink = audienceInk(page, life, aspect)
  let stop: Stop | undefined, since = performance.now(), held: number | undefined
  life.listen<WindowEventMap, 'keydown'>(other, 'keydown', (event) => {
    if (event.altKey || event.ctrlKey || event.metaKey) return
    if (['ArrowRight', 'ArrowLeft', 'PageUp', 'PageDown', ' ', 'Enter', 'b', '.', 'Escape'].includes(event.key)) { event.preventDefault(); key(event.key) }
  })
  life.listen<WindowEventMap, 'pagehide'>(other, 'pagehide', exited)
  life.listen<WindowEventMap, 'pagehide'>(window, 'pagehide', life.close)
  life.listen<HTMLElementEventMap, 'click'>(body, 'click', () => {
    if (ink.active()) return
    if (page.fullscreenElement === null) body.requestFullscreen().catch(report)
    else key('ArrowRight')
  })
  life.until(() => { stop?.(); if (!other.closed) other.close() })
  return {
    mark: ink.mark, choose: ink.choose,
    show: (number, black, effect, duration, paint) => {
      const changed = canvas.getAttribute('aria-label') !== 'Slide ' + number
      if (changed || black) for (const animation of canvas.getAnimations()) animation.cancel()
      if (changed && !black && effect !== undefined && effect !== 'none' && !other.matchMedia('(prefers-reduced-motion: reduce)').matches) {
        const start = effect === 'fade' ? { opacity: 0 } : effect === 'push' ? { transform: 'translateX(100%)' } : { clipPath: 'inset(0 0 0 100%)' }
        canvas.animate([start, { opacity: 1, transform: 'none', clipPath: 'inset(0)' }], duration)
      }
      ink.slide(number, black)
      stop?.()
      canvas.setAttribute('aria-label', 'Slide ' + number)
      canvas.hidden = black
      stop = black ? undefined : paint(canvas)
    },
    close: life.close,
    now: () => performance.now(),
    elapsed: () => (held ?? performance.now()) - since,
    pause: (on) => {
      if (on) held ??= performance.now()
      else if (held !== undefined) { since += performance.now() - held; held = undefined }
    },
  }
}
