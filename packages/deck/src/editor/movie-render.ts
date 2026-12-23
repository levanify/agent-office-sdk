import { PagePainter } from '@office/draw'
import { type Lifetime, movieFrames, rested, writesMovies, writtenMovie, type MovieFrames } from '@office/draw/editor'
import { timelineOn } from '../model/builds.ts'
import { moviePlan, type MovieClip, type MoviePart } from '../model/movie-plan.ts'
import { BuildPlayback } from './build-playback.ts'
import type { DeckView } from './deck-view.ts'
import { morphArrival } from './morph-playback.ts'
import type { SlidePage } from './page-drawings.ts'

export interface MovieChoice {
  readonly lines: 720 | 1080
  readonly framesPerSecond: 24 | 30 | 60
  readonly stillSeconds: number
}
export type MovieResult = { readonly bytes: Uint8Array; readonly durationMs: number } | { readonly why: string }
export const longestMovie = 30 * 60_000
const even = (n: number): number => Math.max(2, Math.round(n / 2) * 2)

interface Shot {
  readonly part: MoviePart
  readonly page: SlidePage
  readonly clock: BuildPlayback
  readonly morphMs: number
  readonly films: readonly (MovieClip & { readonly frames: MovieFrames; readonly spot: SlidePage['spots'][number] })[]
}
type Painter = PagePainter<Path2D, CanvasImageSource>

async function picturesReady(
  view: DeckView,
  painter: Painter,
  pages: Iterable<SlidePage>,
  life: Lifetime,
): Promise<void> {
  const context = new OffscreenCanvas(1, 1).getContext('2d')
  if (context === null) throw new Error('This browser has no room for a canvas')
  for (const page of pages) painter.draw(context, page.instructions)
  for (let waited = 0; view.pictures.opening && life.open && waited < 30_000; waited += 20) await rested(life, 20)
}
function moved(context: OffscreenCanvasRenderingContext2D, part: MoviePart, ms: number, width: number, height: number) {
  const share = part.transitionMs === 0 ? 1 : Math.min(1, ms / part.transitionMs)
  if (share >= 1 || part.morphFrom !== undefined) return
  if (part.transition === 'push') context.translate(width * (1 - share), 0)
  else if (part.transition === 'wipe') {
    context.beginPath()
    context.rect(width * (1 - share), 0, width * share, height)
    context.clip()
  }
}
export async function renderMovie(
  view: DeckView,
  choice: MovieChoice,
  progress: (share: number) => void,
  life: Lifetime,
): Promise<MovieResult | undefined> {
  const deck = view.deck.copied(),
    { parts, durationMs } = moviePlan(deck, choice.stillSeconds * 1000)
  if (parts.length === 0) return { why: 'There is no slide to show in the movie' }
  if (durationMs > longestMovie) return { why: 'A movie can last 30 minutes. Shorten the slide times or the range' }
  const scale = choice.lines / deck.size.height,
    size = {
      width: even(deck.size.width * scale),
      height: even(deck.size.height * scale),
      framesPerSecond: choice.framesPerSecond,
    },
    heard = parts.flatMap((part) => part.clips.filter((clip) => clip.heard).map((clip) => ({ part, ...clip })))
  if (!(await writesMovies(size, false)))
    return { why: 'This browser cannot write movies. Use a current version of Chrome, Edge or Safari' }
  if (heard.length > 0 && !(await writesMovies(size, true)))
    return { why: 'This browser cannot write sound into a movie. Use Chrome on a Mac or on Windows' }
  const pages = new Map<string, SlidePage>()
  for (const entry of deck.slides) {
    if (!parts.some((p) => p.slide === entry.id || p.morphFrom === entry.id)) continue
    const page = view.shown.page(entry)
    if (page !== undefined) pages.set(entry.id, page)
  }
  const painter: Painter = new PagePainter(
    { path: (path) => new Path2D(path), picture: view.pictures.picture },
    view.fonts,
  )
  await picturesReady(view, painter, pages.values(), life)
  const kept = { deck, shown: { page: (entry: { readonly id: string }) => pages.get(entry.id) } }
  let shot: Shot | undefined
  const leave = (): void => {
    for (const film of shot?.films ?? []) film.frames.close()
    shot = undefined
  }
  const enter = async (part: MoviePart): Promise<Shot | undefined> => {
    leave()
    const page = pages.get(part.slide)
    if (page === undefined) return undefined
    const timeline = timelineOn(deck.tree(page.entry.path)),
      arrival = part.morphFrom === undefined ? undefined : morphArrival(kept, part.morphFrom, part.transitionMs),
      films: Shot['films'][number][] = []
    for (const clip of part.clips) {
      const spot = page.spots.find((s) => s.id === clip.shape)
      if (clip.clip.kind === 'video' && spot !== undefined)
        films.push({ ...clip, spot, frames: await movieFrames(clip.bytes) })
    }
    shot = {
      part,
      page,
      films,
      clock: new BuildPlayback(timeline?.steps ?? [], [], deck.size, arrival),
      morphMs: arrival?.duration ?? 0,
    }
    return shot
  }
  const paint = async (context: OffscreenCanvasRenderingContext2D, ms: number): Promise<void> => {
    const part = parts.findLast((p) => p.startMs <= ms) ?? parts[0],
      now = part === undefined ? undefined : shot?.part === part ? shot : await enter(part)
    context.setTransform(1, 0, 0, 1, 0, 0)
    context.globalAlpha = 1
    context.fillStyle = '#000000'
    context.fillRect(0, 0, size.width, size.height)
    if (now === undefined || part === undefined) return
    const at = ms - part.startMs
    now.clock.seek(at - now.morphMs)
    context.save()
    context.scale(size.width / deck.size.width, size.height / deck.size.height)
    moved(context, part, at, deck.size.width, deck.size.height)
    context.beginPath()
    context.rect(0, 0, deck.size.width, deck.size.height)
    context.clip()
    context.fillStyle = '#ffffff'
    context.fillRect(0, 0, deck.size.width, deck.size.height)
    painter.draw(context, now.clock.frame(now.page).instructions)
    for (const { clip, frames, spot } of now.films) {
      const { x, y, width, height } = spot.position
      context.drawImage(await frames.at(Math.min(clip.startMs + at, clip.endMs)), x, y, width, height)
    }
    context.restore()
    const fade = part.transition === 'fade' || (part.transition === 'morph' && part.morphFrom === undefined)
    if (fade && at < part.transitionMs) {
      context.globalAlpha = 1 - at / part.transitionMs
      context.fillStyle = '#000000'
      context.fillRect(0, 0, size.width, size.height)
      context.globalAlpha = 1
    }
  }
  const sounds = heard.map(({ part, clip, bytes }) => ({
    bytes,
    atMs: part.startMs,
    lastsMs: part.durationMs,
    startMs: clip.startMs,
    endMs: clip.endMs,
    fadeInMs: clip.fadeInMs,
    fadeOutMs: clip.fadeOutMs,
  }))
  try {
    const bytes = await writtenMovie({ ...size, durationMs, sounds, paint, progress, life })
    return bytes === undefined ? undefined : { bytes, durationMs }
  } finally {
    leave()
  }
}
