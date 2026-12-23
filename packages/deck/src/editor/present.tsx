import { SlideMedia } from './media-player.tsx'
import { timelineOn } from '../model/builds.ts'
import { morphArrival } from './morph-playback.ts'
import { BuildPlayer } from './build-player.tsx'
import { timingOf } from '../model/transition.ts'
import type { NavigationAction } from '../model/navigation.ts'
import { useState, type KeyboardEvent, type ReactNode } from 'react'
import { Lifetime, slideTransition, fullScreen, takeKeys, usePart, useRead } from '@office/draw/editor'
import { PlaybackLinks } from './playback-links.tsx'
import type { DeckView } from './deck-view.ts'
import { nextShown, presentedOn } from './presenting.ts'

interface Sequence {
  readonly origin: string
  readonly destinations: readonly string[]
  readonly index: number
}
const keepsKeys = (end: HTMLElement | null): void => {
  takeKeys(end?.parentElement ?? undefined)
}
function Show({ view, slide }: { readonly view: DeckView; readonly slide: string }): ReactNode {
  const [black, setBlack] = useState(false),
    [ended, setEnded] = useState(false),
    [previous, setPrevious] = useState<string>(),
    [sequence, setSequence] = useState<Sequence>(),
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
  const currentSlide = view.deck.slides[number - 1]
  const tree = useRead(view.host, ({ reader }) =>
    currentSlide === undefined ? undefined : reader.tree(currentSlide.path),
  )
  const timeline = timelineOn(tree)
  const builds = timeline?.steps ?? [],
    paths = timeline?.paths ?? []
  const { transition, transitionSpeed, advanceMs } = timingOf(tree)
  const duration = transitionSpeed === 'slow' ? 1000 : transitionSpeed === 'med' ? 650 : 350
  const arrival =
    transition === 'morph' && previous !== undefined && view.deck.slides[number - 2]?.id === previous
      ? morphArrival(view, previous, duration)
      : undefined
  const leave = (): void => {
    view.showSlide(slide)
    view.present(undefined)
  }
  const jump = (id: string, route?: Sequence): void => {
    if (view.presenting !== slide || !view.deck.slides.some((s) => s.id === id)) return
    setPrevious(slide)
    setSequence(route)
    view.present(id)
  }
  const follow = (action: NavigationAction): void => {
    const lookup = (address: string) => view.deck.slides[Number(address.slice(6)) - 1]?.id
    if ('sequence' in action) {
      const destinations = action.sequence.flatMap((address) => lookup(address) ?? [])
      const [first] = destinations
      if (first !== undefined) jump(first, { origin: slide, destinations, index: 0 })
      return
    }
    const target = 'slide' in action ? lookup(action.slide) : previous
    if (target !== undefined) jump(target)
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
    if (sequence !== undefined && Number.isFinite(by)) {
      const available = new Set<string>(view.deck.slides.map((s) => s.id))
      for (let index = sequence.index + by; index >= 0 && index < sequence.destinations.length; index += by) {
        const id = sequence.destinations[index]
        if (id !== undefined && available.has(id)) {
          jump(id, { ...sequence, index })
          return
        }
      }
      if (available.has(sequence.origin)) {
        jump(sequence.origin)
        return
      }
      setSequence(undefined)
    }
    const next = nextShown(view, slide, by)
    if (next !== undefined) jump(next)
    else if (by === 1) setEnded(true)
  }
  const enter = (surface: HTMLDivElement): (() => void) => {
    const life = new Lifetime()
    if (arrival === undefined) life.until(slideTransition(surface, transition, duration))
    if (advanceMs !== undefined && advanceMs !== null)
      life.after(advanceMs, () => {
        if (view.presenting === slide) go(1)
      })
    return life.close
  }
  const keys = (event: KeyboardEvent<HTMLDivElement>): void => {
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
        takeKeys(event.currentTarget)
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
        <p ref={keepsKeys}>End of the slides. Click to leave</p>
      ) : black ? null : (
        <div key={slide} ref={enter} style={{ position: 'absolute', inset: 0 }}>
          {arrival !== undefined || builds.length > 0 || paths.length > 0 ? (
            <BuildPlayer
              arrival={arrival}
              key={JSON.stringify([builds, paths, view.deck.size, arrival?.duration, previous])}
              paths={paths}
              view={view}
              slide={slide}
              builds={builds}
              follow={follow}
            />
          ) : (
            <>
              <canvas tabIndex={-1} ref={presentedOn(view, slide)} aria-hidden="true" />
              <PlaybackLinks view={view} slide={slide} follow={follow} />
            </>
          )}
          {currentSlide === undefined || timeline === undefined ? null : (
            <SlideMedia view={view} entry={currentSlide} tracks={timeline.media} />
          )}
        </div>
      )}
    </div>
  )
}
export function Present({ view }: { readonly view: DeckView }): ReactNode {
  const slide = usePart(view.followers, 'state', () => view.presenting)
  return slide === undefined ? null : <Show view={view} slide={slide} />
}
