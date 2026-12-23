import { timelineOn } from './builds.ts'
import type { DeckReader } from './deck.ts'
import type { SlideId } from './ids.ts'
import { mediaTrack, type Clip } from './media.ts'
import { movieHasSound } from './movie.ts'
import { shapesOn } from './shapes.ts'
import { slidesOfShow } from './slide-show.ts'
import { timingOf, transitionLength, type Transition } from './transition.ts'

export interface MovieClip {
  readonly shape: string
  readonly clip: Clip
  readonly bytes: Uint8Array
  readonly heard: boolean
}
export interface MoviePart {
  readonly slide: SlideId
  readonly startMs: number
  readonly durationMs: number
  readonly transition: Transition
  readonly transitionMs: number
  readonly morphFrom: SlideId | undefined
  readonly clips: readonly MovieClip[]
}
export interface MoviePlan {
  readonly parts: readonly MoviePart[]
  readonly durationMs: number
  readonly waits: number
}

export function moviePlan(deck: DeckReader, stillMs: number): MoviePlan {
  const parts: MoviePart[] = []
  let startMs = 0,
    waits = 0
  for (const entry of slidesOfShow(deck)) {
    const tree = deck.tree(entry.path),
      timeline = timelineOn(tree),
      { transition = 'none', transitionSpeed, advanceMs } = timingOf(tree),
      before = deck.slides[deck.slides.findIndex((s) => s.id === entry.id) - 1]?.id,
      morphFrom = transition === 'morph' && before !== undefined && parts.at(-1)?.slide === before ? before : undefined,
      transitionMs = transition === 'none' ? 0 : transitionLength(transitionSpeed),
      tracks = timeline?.media ?? []
    const found = shapesOn(tree).flatMap((shape): readonly MovieClip[] => {
      const track = shape.hidden ? undefined : mediaTrack(deck, shape.element, tracks)
      return track === undefined
        ? []
        : [
            {
              shape: shape.id,
              clip: track.clip,
              bytes: track.bytes,
              heard: track.clip.kind === 'audio' || movieHasSound(track.bytes),
            },
          ]
    })
    const clips = found.filter(({ clip }) => clip.playback === 'automatic'),
      last = timeline?.steps.at(-1),
      builds = last === undefined ? 0 : last.startMs + last.durationMs
    const durationMs =
      advanceMs ??
      Math.max(
        stillMs,
        (morphFrom === undefined ? 0 : transitionMs) + builds,
        transitionMs,
        ...clips.map(({ clip }) => clip.endMs - clip.startMs),
      )
    waits += found.length - clips.length + (timeline?.paths.length ?? 0)
    parts.push({ slide: entry.id, startMs, durationMs, transition, transitionMs, morphFrom, clips })
    startMs += durationMs
  }
  return { parts, durationMs: startMs, waits }
}
