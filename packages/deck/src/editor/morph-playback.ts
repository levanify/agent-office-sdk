import { cosine, sine, upright, type Instruction, type Matrix, type Placement } from '@office/draw'
import { morphPairs } from '../model/morph.ts'
import type { PlacedShape } from '../layout/placed-shape.ts'
import type { BuildFrame } from './build-playback.ts'
import type { DeckReader } from '../model/deck.ts'
import type { SlideEntry } from '../model/slides.ts'
import type { SlidePage } from './page-drawings.ts'

interface Pages {
  readonly deck: DeckReader
  readonly shown: { readonly page: (entry: SlideEntry) => SlidePage | undefined }
}

const identity = [1, 0, 0, 1, 0, 0] as const
const centerX = (p: Placement) => p.x + p.width / 2
const centerY = (p: Placement) => p.y + p.height / 2
function between(from: Placement, to: Placement, amount: number): Matrix {
  const mix = (a: number, b: number) => a + (b - a) * amount
  const angle = from.rotation + (upright(to.rotation - from.rotation + 180) - 180) * amount
  const sx = from.width === 0 ? 1 : mix(from.width, to.width) / from.width
  const sy = from.height === 0 ? 1 : mix(from.height, to.height) / from.height
  const u = cosine(from.rotation),
    v = sine(from.rotation),
    w = cosine(angle),
    z = sine(angle)
  const a = w * sx * u + z * sy * v,
    b = z * sx * u - w * sy * v,
    c = w * sx * v - z * sy * u,
    d = z * sx * v + w * sy * u
  const x = centerX(from),
    y = centerY(from)
  return [a, b, c, d, mix(x, centerX(to)) - a * x - c * y, mix(y, centerY(to)) - b * x - d * y]
}
function backdrop(page: SlidePage): readonly Instruction[] {
  return [...page.drawn.background, ...page.drawn.behind.flatMap((shape) => shape.instructions)]
}
function pairsOn(view: Pages, previous: SlidePage, current: SlidePage) {
  const pairs = morphPairs(view.deck.tree(previous.entry.path), view.deck.tree(current.entry.path))
  const origins = new Map(previous.drawn.shapes.map((s) => [s.id, s]))
  const from = new Map<PlacedShape, PlacedShape>(),
    to = new Map<PlacedShape, PlacedShape>()
  for (const shape of current.drawn.shapes) {
    const pair = shape.id === undefined ? undefined : pairs.get(shape.id)
    const origin = pair === undefined ? undefined : origins.get(pair.origin.id)
    if (origin === undefined) continue
    from.set(shape, origin)
    to.set(origin, shape)
  }
  return { previous, current, from, to }
}
export interface Arrival {
  readonly duration: number
  readonly frame: (page: SlidePage, progress: number) => BuildFrame | undefined
}
export function morphArrival(view: Pages, source: string, duration: number): Arrival {
  let pairs: ReturnType<typeof pairsOn> | undefined
  return {
    duration,
    frame: (page, progress) => {
      const slides = view.deck.slides,
        entry = slides[slides.findIndex((s) => s.id === page.entry.id) - 1]
      if (entry?.id !== source) return undefined
      const previous = view.shown.page(entry)
      if (previous === undefined) return undefined
      if (pairs?.current !== page || pairs.previous !== previous) pairs = pairsOn(view, previous, page)
      const instructions: Instruction[] = [],
        placements = new Map<string, { readonly matrix: Matrix; readonly opacity: number }>()
      const paint = (inside: readonly Instruction[], opacity: number, matrix: Matrix = identity) => {
        if (opacity > 0) instructions.push({ kind: 'group', matrix, opacity, inside })
      }
      paint(backdrop(previous), 1)
      paint(backdrop(page), progress)
      for (const shape of previous.drawn.shapes) {
        const end = pairs.to.get(shape)
        if (end === undefined) paint(shape.instructions, 1 - progress)
        else paint(shape.instructions, Math.min(1, 2 * (1 - progress)), between(shape.position, end.position, progress))
      }
      for (const shape of page.drawn.shapes) {
        const start = pairs.from.get(shape)
        const matrix = start === undefined ? identity : between(shape.position, start.position, 1 - progress)
        const opacity = start === undefined ? progress : Math.min(1, 2 * progress)
        if (shape.id !== undefined) placements.set(shape.id, { matrix, opacity })
        paint(shape.instructions, opacity, matrix)
      }
      return { instructions, placements }
    },
  }
}
