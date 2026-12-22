import { useState, type KeyboardEvent, type ReactNode } from 'react'
import { fullScreen, usePart } from '@office/draw/editor'
import { PlaybackLinks } from './playback-links.tsx'
import type { DeckView } from './deck-view.ts'
import { nextShown, presentedOn } from './presenting.ts'

function Show({ view, slide }: { readonly view: DeckView; readonly slide: string }): ReactNode {
  const [black, setBlack] = useState(false),
    [ended, setEnded] = useState(false),
    [screen] = useState(() =>
      fullScreen(
        () => {
          view.present(undefined)
        },
        () => {
          view.say('Your browser shows this without the full screen')
        },
      ),
    ),
    number = usePart(view.followers, 'state', () => view.deck.slides.findIndex((s) => s.id === slide) + 1)
  const leave = (): void => {
    view.showSlide(slide)
    view.present(undefined)
  }
  const go = (by: number): void => {
    if (black) {
      setBlack(false)
      return
    }
    if (ended) {
      if (by > 0) leave()
      else setEnded(false)
      return
    }
    const next = nextShown(view, slide, by)
    if (next !== undefined) view.present(next)
    else if (by === 1) setEnded(true)
  }
  const keys = (event: KeyboardEvent): void => {
    event.stopPropagation()
    if (event.metaKey || event.ctrlKey || event.altKey) return
    switch (event.key) {
      case 'ArrowRight':
      case 'ArrowDown':
      case ' ':
      case 'Enter':
      case 'PageDown':
      case 'n':
        event.preventDefault()
        go(1)
        return
      case 'ArrowLeft':
      case 'ArrowUp':
      case 'Backspace':
      case 'PageUp':
      case 'p':
        event.preventDefault()
        go(-1)
        return
      case 'Home':
        event.preventDefault()
        setEnded(false)
        go(-Infinity)
        return
      case 'End':
        event.preventDefault()
        go(Infinity)
        return
      case 'b':
      case '.':
        event.preventDefault()
        setBlack(!black)
        return
      case 'Escape':
        event.preventDefault()
        leave()
        return
      default:
    }
  }
  return (
    <div
      ref={screen}
      className="ao-present"
      tabIndex={-1}
      role="document"
      aria-label={ended ? 'End of the slides' : `Slide ${number}`}
      onKeyDown={keys}
      onClick={() => {
        go(1)
      }}
      onContextMenu={(event) => {
        event.preventDefault()
        go(-1)
      }}
    >
      {ended ? (
        <p>End of the slides. Click to leave</p>
      ) : black ? null : (
        <>
          <canvas key={slide} tabIndex={-1} ref={presentedOn(view, slide)} aria-hidden="true" />
          <PlaybackLinks view={view} slide={slide} />
        </>
      )}
    </div>
  )
}
export function Present({ view }: { readonly view: DeckView }): ReactNode {
  const slide = usePart(view.followers, 'state', () => view.presenting)
  return slide === undefined ? null : <Show view={view} slide={slide} />
}
