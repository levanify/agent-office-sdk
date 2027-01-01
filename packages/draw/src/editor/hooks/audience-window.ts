import { slideTransition } from './slide-transition.ts'
import type { AudienceMark } from '@office/core'
import { audienceInk, type Overlay } from './audience-ink.ts'
import { Lifetime, type Stop } from './lifetime.ts'
import { asked, beginWith } from './page-runner.ts'
import { nothingHasKeys } from './text-field.ts'

export interface Audience {
  readonly strokes: Overlay['strokes']
  readonly show: (
    number: number,
    black: boolean,
    effect: 'fade' | 'push' | 'wipe' | 'none' | 'morph' | undefined,
    duration: number,
    paint: (canvas: HTMLCanvasElement) => Stop,
  ) => void
  readonly mark: (mark: AudienceMark) => void
  readonly choose: (tool: 'none' | 'ink' | 'laser') => void
  readonly close: Stop
  readonly now: () => number
  readonly elapsed: () => number
  readonly pause: (on: boolean) => void
}

export function audienceWindow(
  key: (pressed: string) => void,
  exited: Stop,
  report: (error: unknown) => void,
  aspect: number,
): Audience | undefined {
  const other = window.open('', '_blank', 'popup,width=1100,height=680')
  if (other === null) return undefined
  other.opener = null
  const life = new Lifetime(),
    page = other.document,
    canvas = page.createElement('canvas'),
    body = page.body
  page.title = 'Audience'
  body.style.cssText = 'margin:0;background:#000;overflow:hidden'
  canvas.style.cssText = 'width:100vw;height:100vh'
  body.append(canvas)
  const ink = audienceInk(page, life, aspect)
  let stop: Stop | undefined,
    cancel: Stop | undefined,
    since = performance.now(),
    held: number | undefined
  life.listen<WindowEventMap, 'keydown'>(other, 'keydown', (event) => {
    if (event.altKey || event.ctrlKey || event.metaKey) return
    if (['ArrowRight', 'ArrowLeft', 'PageUp', 'PageDown', ' ', 'Enter', 'b', '.', 'Escape'].includes(event.key)) {
      event.preventDefault()
      key(event.key)
    }
  })
  life.listen<DocumentEventMap, 'keydown'>(document, 'keydown', (event) => {
    if (event.key !== 'Escape' || !nothingHasKeys()) return
    event.preventDefault()
    exited()
  })
  life.listen<WindowEventMap, 'pagehide'>(other, 'pagehide', exited)
  life.listen<WindowEventMap, 'pagehide'>(window, 'pagehide', life.close)
  life.listen<HTMLElementEventMap, 'click'>(body, 'click', () => {
    if (ink.active()) return
    if (page.fullscreenElement === null)
      beginWith(
        asked(() => body.requestFullscreen()),
        () => undefined,
        report,
      )
    else key('ArrowRight')
  })
  life.until(() => {
    cancel?.()
    stop?.()
    if (!other.closed) other.close()
  })
  return {
    strokes: ink.strokes,
    mark: ink.mark,
    choose: ink.choose,
    show: (number, black, effect, duration, paint) => {
      const changed = canvas.getAttribute('aria-label') !== 'Slide ' + number
      if (changed || black) cancel?.()
      if (changed && !black) cancel = slideTransition(canvas, effect, duration)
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
      else if (held !== undefined) {
        since += performance.now() - held
        held = undefined
      }
    },
  }
}
