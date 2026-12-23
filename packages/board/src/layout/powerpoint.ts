import { isRefusal, refuse, type Refusal } from '@office/core'
import type { FontBook } from '@office/draw'
import { Board, distance, type Frame } from '../model/frame.ts'
import { objectId } from '../model/spatial-index.ts'
import { pages } from './pages.ts'

const prefix = 'board.pptx:'
const invalid = () => refuse('invalid', 'Use board.pptx:1:b_1,b_2 with a positive scale and distinct root frame IDs')
export function boardPowerPoint({
  frames,
  scale,
}: {
  readonly frames: readonly string[]
  readonly scale: number
}): { readonly format: 'office'; readonly place: string } | Refusal {
  if (
    !Array.isArray(frames) ||
    frames.length === 0 ||
    frames.length > 200 ||
    frames.some((id) => !objectId.safeParse(id).success) ||
    new Set(frames).size !== frames.length ||
    !Number.isFinite(scale) ||
    scale <= 0
  )
    return invalid()
  const place = prefix + String(scale) + ':' + frames.join(',')
  return place.length > 2000 ? invalid() : { format: 'office', place }
}
export function slideSelection(place: string) {
  if (!place.startsWith(prefix)) return refuse('unsupported', 'Choose a Board PowerPoint export')
  if (place.length > 2000) return invalid()
  const [amount, ids, extra] = place.slice(prefix.length).split(':')
  if (
    ids === undefined ||
    extra !== undefined ||
    amount === undefined ||
    !/^\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(amount)
  )
    return invalid()
  const frames = ids.split(','),
    scale = Number(amount)
  const result = boardPowerPoint({ frames, scale })
  return isRefusal(result) ? result : { frames, scale }
}

export function clippedFace(
  frame: Frame,
  bounds: { readonly x: number; readonly y: number; readonly width: number; readonly height: number },
  scale: number,
  fonts: FontBook,
) {
  const face = { ...frame, x: distance.parse(0), y: distance.parse(0), parent: null }
  const state = new Board('', [face])
  return pages(state, [{ title: '', bounds, scale, root: face.id }], fonts)
}
