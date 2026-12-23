import { maxInkPoints } from '../model/slide-ink.ts'
import { addInk } from './raw-edits.ts'
import { slidesOfShow } from '../model/slide-show.ts'
import { timingOf, type SlideTiming } from '../model/transition.ts'
import { useState, type ReactNode } from 'react'
import { isRefusal } from '@office/core'
import { audienceWindow, Lifetime, Press, usePartOfFile, type Audience, useRead } from '@office/draw/editor'
import { notesOf } from '../model/notes.ts'
import type { DeckReader } from '../model/deck.ts'
import type { DeckView } from './deck-view.ts'
import type { PresentationSession, ShowCommand, ShowState } from './presentation-session.ts'
import { followShow } from './remote-show.ts'
import { presentedOn } from './presenting.ts'

export interface Showing {
  readonly life: Lifetime
  readonly audience: Audience
  readonly state: ShowState
  readonly leave: () => void
}
const destinations = (deck: DeckReader) =>
  slidesOfShow(deck).map((slide) => ({ id: String(slide.id), number: deck.slides.indexOf(slide) + 1 }))
export function beginShow(
  view: DeckView,
  session: PresentationSession,
  update: (show: Showing | undefined) => void,
): void {
  const slides = destinations(view.deck).map(({ id }) => id)
  const first = slides.includes(view.choice.slide) ? view.choice.slide : slides[0]
  if (first === undefined || !view.canEdit) {
    view.say('Choose a visible slide in a deck you can edit')
    return
  }
  const leave = (): void => {
    const current = session.read()
    if (!isRefusal(current)) session.send({ action: 'exit', revision: current.revision })
  }
  const audience = audienceWindow(
    (key) => {
      const current = session.read()
      if (isRefusal(current)) return
      const action =
        key === 'Escape'
          ? 'exit'
          : current.black
            ? 'show'
            : key === 'b' || key === '.'
              ? 'black'
              : key === 'ArrowLeft' || key === 'PageUp'
                ? 'previous'
                : 'next'
      session.send({ action, revision: current.revision })
    },
    leave,
    () => {
      view.say('The audience window could not enter full screen')
    },
    view.deck.size.width / view.deck.size.height,
  )
  if (audience === undefined) {
    view.say('Allow the audience window to start Presenter view')
    return
  }
  const timing = (slide: string): SlideTiming => {
    const entry = view.deck.slides.find((s) => s.id === slide)
    return timingOf(entry === undefined ? undefined : view.deck.tree(entry.path))
  }
  const life = new Lifetime(),
    detach = view.lifetime.until(life.close)
  life.follow(view.host.subscribe, () => {
    const current = destinations(view.deck)
    if (!view.canEdit || current.length !== slides.length || current.some((s, i) => s.id !== slides[i])) leave()
  })
  const release = session.begin(
    slides,
    first,
    (state) => {
      if (state === undefined) {
        detach()
        audience.close()
        update(undefined)
        return
      }
      const last = state.slide,
        { transition, transitionSpeed } = timing(last)
      audience.show(
        view.deck.slides.findIndex((s) => s.id === last) + 1,
        state.black,
        transition,
        transitionSpeed === 'slow' ? 1000 : transitionSpeed === 'med' ? 650 : 350,
        presentedOn(view, last),
      )
      update({ state, audience, leave, life })
    },
    audience.mark,
    { now: audience.now, after: life.after, duration: (slide) => timing(slide).advanceMs ?? undefined },
  )
  life.until(release)
}
const time = (ms: number): string => Math.floor(ms / 60000) + ':' + String(Math.floor(ms / 1000) % 60).padStart(2, '0')
function Elapsed({ audience, view }: { readonly audience: Audience; readonly view: DeckView }): ReactNode {
  const [elapsed, tick] = useState(0)
  const [timer] = useState(
    () => () =>
      view.lifetime.every(250, () => {
        tick(audience.elapsed())
      }),
  )
  return (
    <output ref={timer} aria-label="Elapsed time">
      {time(elapsed)}
    </output>
  )
}
export function Presenter({
  view,
  session,
  show,
}: {
  readonly view: DeckView
  readonly session: PresentationSession
  readonly show: Showing
}): ReactNode {
  const { state, audience, leave } = show
  const [remote, setRemote] = useState<Lifetime>()
  const toggle = (): void => {
    if (remote !== undefined) {
      remote.close()
      setRemote(undefined)
      return
    }
    if (session.channel === undefined) return
    const link = new Lifetime()
    link.until(show.life.until(link.close))
    setRemote(link)
    link.until(
      followShow(
        session,
        session.channel,
        (tick) => {
          link.after(1_000, () => {
            void tick()
          })
        },
        () => {
          if (!link.open) {
            if (show.life.open)
              view.say('Agent control stopped locally. The server will end the session within 30 seconds.')
            return
          }
          link.close()
          setRemote(undefined)
          view.say('Agent control stopped. The presenter still controls the show.')
        },
      ),
    )
  }
  const [tool, point] = useState<'none' | 'ink' | 'laser'>('none')
  const choose = (next: 'none' | 'ink' | 'laser'): void => {
    audience.choose(next)
    point(next)
  }
  const [inkMessage, sayInk] = useState<{ readonly revision: number; readonly text: string }>()
  const [paused, pause] = useState(false)
  const slides = usePartOfFile(view.host, ({ reader }) => reader.slides),
    choices = useRead(view.host, ({ reader }) => destinations(reader))
  const current = slides.find((s) => s.id === state.slide)
  const notes = usePartOfFile(view.host, ({ role, reader }) =>
    current !== undefined && (role === 'owner' || role === 'editor') ? notesOf(reader, current.path) : '',
  )
  const move = (action: Exclude<ShowCommand['action'], 'jump' | 'laser' | 'ink'>): void => {
    session.send({ action, revision: state.revision })
  }
  const canSaveInk = usePartOfFile(view.host, () => view.canEdit && view.can('addInk'))
  const saveInk = (): void => {
    if (!canSaveInk || state.black) return
    const strokes = audience.strokes(maxInkPoints),
      say = (text: string): void => {
        sayInk({ revision: state.revision, text })
      }
    if (strokes === undefined) say('Too many points. Erase and draw fewer strokes.')
    else if (strokes.length === 0) say('Draw a stroke before saving.')
    else if (view.edit([addInk(state.slide, strokes)], 'Save ink')) {
      audience.mark({ action: 'erase' })
      say('Ink added to this slide. New marks clear when you leave it.')
    }
  }
  const timed = usePartOfFile(view.host, ({ reader }) =>
    current === undefined ? undefined : (timingOf(reader.tree(current.path)).advanceMs ?? undefined),
  )
  const playing = state.playback === 'looping' || state.playback === 'playing'
  const number = (slide: string): number => slides.findIndex((s) => s.id === slide) + 1
  return (
    <div
      className="ao-presenter"
      role="dialog"
      aria-label="Presenter view"
      onKeyDown={(event) => {
        event.stopPropagation()
        if (event.key === 'Escape') leave()
      }}
    >
      <div className="ao-row">
        <strong>Presenter view</strong>
        <Elapsed view={view} audience={audience} />
        <Press
          says={paused ? 'Resume timer' : 'Pause timer'}
          look="plain"
          onPress={() => {
            audience.pause(!paused)
            pause(!paused)
          }}
        />
        {session.channel === undefined ? null : (
          <Press
            says={remote === undefined ? 'Allow my agents to control this show' : 'Stop agent control'}
            look="plain"
            onPress={toggle}
          />
        )}
        <Press says="End show" look="plain" onPress={leave} />
      </div>
      {timed === undefined ? null : (
        <div className="ao-row">
          <small>
            {timed / 1000} seconds · {state.playback}
          </small>
          {playing ? (
            <Press
              says="Pause playback"
              look="plain"
              onPress={() => {
                move('pause')
              }}
            />
          ) : (
            <>
              <Press
                says={state.playback === 'paused' ? 'Resume playback' : 'Play timings'}
                off={state.black}
                look="plain"
                onPress={() => {
                  move('play')
                }}
              />
              <Press
                says="Loop visible slides"
                off={state.black}
                look="plain"
                onPress={() => {
                  move('loop')
                }}
              />
            </>
          )}
        </div>
      )}
      <div className="ao-preview-pair">
        <div>
          <h3>
            Slide {number(state.slide)}
            {state.black ? ' · Black screen' : ''}
          </h3>
          <canvas ref={presentedOn(view, state.slide)} />
        </div>
        <div>
          {state.next === undefined ? (
            <h3>Last slide</h3>
          ) : (
            <>
              <h3>Next · Slide {number(state.next)}</h3>
              <canvas ref={presentedOn(view, state.next)} />
            </>
          )}
        </div>
      </div>
      <div className="ao-row">
        <label>
          Jump to slide
          <select
            className="ao-choice ao-boxed"
            value={state.slide}
            onChange={(event) => {
              session.send({ action: 'jump', revision: state.revision, slide: event.currentTarget.value })
            }}
          >
            {choices.map(({ id, number }) => (
              <option key={id} value={id}>
                Slide {number}
              </option>
            ))}
          </select>
        </label>
        <Press
          says="Previous slide"
          off={state.previous === undefined}
          look="plain"
          onPress={() => {
            move('previous')
          }}
        />
        <Press
          says="Next slide"
          off={state.next === undefined}
          look="main"
          onPress={() => {
            move('next')
          }}
        />
        <Press
          says={state.black ? 'Show slide' : 'Black screen'}
          look="plain"
          onPress={() => {
            move(state.black ? 'show' : 'black')
          }}
        />
      </div>
      <div className="ao-row">
        <Press
          says={tool === 'laser' ? 'Stop pointing' : 'Laser pointer'}
          off={state.black}
          look="plain"
          onPress={() => {
            choose(tool === 'laser' ? 'none' : 'laser')
          }}
        />
        <Press
          says={tool === 'ink' ? 'Stop drawing' : 'Draw on slide'}
          off={state.black}
          look="plain"
          onPress={() => {
            choose(tool === 'ink' ? 'none' : 'ink')
          }}
        />
        <Press
          says="Erase ink"
          off={state.black}
          look="plain"
          onPress={() => {
            move('erase')
          }}
        />
        {canSaveInk ? <Press says="Save ink" off={state.black} look="plain" onPress={saveInk} /> : null}
        <small role="status">
          {inkMessage?.revision === state.revision ? inkMessage.text : 'Unsaved marks clear when you leave this slide.'}
        </small>
      </div>
      <section>
        <h3>Speaker notes</h3>
        <p>{notes}</p>
      </section>
      <small>Share only the Audience window. Click inside it to enter full screen.</small>
    </div>
  )
}
