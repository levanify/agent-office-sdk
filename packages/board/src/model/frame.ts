import { lastingNumber, lastingText, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { objectId } from './spatial-index.ts'
import type { Region } from './viewport.ts'

export const distance = lastingNumber('WorldDistance').refine(n => Math.abs(n) <= 17_592_186_044_416)
export const extent = lastingNumber('WorldExtent').refine(n => n > 0 && n <= 17_592_186_044_416)
export const label = lastingText('FrameLabel', 32767)
export const position = record({ parent: objectId.nullable(), x: distance, y: distance })
export const frame = record({
  id: objectId, parent: objectId.nullable(), x: distance, y: distance,
  width: extent, height: extent, label, clip: z.boolean(), locked: z.boolean(),
})
export type Frame = z.output<typeof frame>
export type FrameId = Frame['id']
export interface BoardReader { readonly title: string; readonly frames: ReadonlyMap<FrameId, Frame> }
export class Board implements BoardReader {
  readonly title: string
  readonly #frames = new Map<FrameId, Frame>()
  constructor(title: string, frames: readonly Frame[]) {
    this.title = title
    for (const item of frames) this.put(item)
  }
  get frames(): ReadonlyMap<FrameId, Frame> { return this.#frames }
  put(item: Frame): void { this.#frames.set(item.id, item) }
  remove(id: FrameId): void { this.#frames.delete(id) }
}

export function ancestry(state: BoardReader, id: FrameId | null, exclude?: FrameId): readonly Frame[] | Refusal<'deleted' | 'invalid'> {
  const chain: Frame[] = []
  const seen = new Set<FrameId>()
  let next = id
  while (next !== null) {
    if (next === exclude || seen.has(next)) return refuse('invalid', 'A frame cannot contain itself')
    const item = state.frames.get(next)
    if (item === undefined) return refuse('deleted', 'Choose an existing frame')
    seen.add(next)
    chain.push(item)
    next = item.parent
  }
  return chain.reverse()
}

export function origin(chain: readonly Frame[]) {
  let x = 0, y = 0
  for (const item of chain) {
    x += item.x
    y += item.y
  }
  return { x, y }
}

function intersect(a: Region, b: Region): Region {
  return { left: Math.max(a.left, b.left), top: Math.max(a.top, b.top), right: Math.min(a.right, b.right), bottom: Math.min(a.bottom, b.bottom) }
}

interface Placed { readonly x: number; readonly y: number; readonly clip?: Region | undefined }
export function scene(state: BoardReader | undefined) {
  if (state === undefined) return []
  const placed = new Map<FrameId, Placed>()
  return Array.from(state.frames.values(), item => {
    const path: Frame[] = []
    let next: Frame | undefined = item
    while (next !== undefined && !placed.has(next.id)) {
      path.push(next)
      next = next.parent === null ? undefined : state.frames.get(next.parent)
    }
    let from: Placed = (next === undefined ? undefined : placed.get(next.id)) ?? { x: 0, y: 0 }
    for (const node of path.reverse()) {
      const x = from.x + node.x, y = from.y + node.y
      const box = { left: x, top: y, right: x + node.width, bottom: y + node.height }
      const paint = from.clip === undefined ? box : intersect(box, from.clip)
      from = { x, y, clip: node.clip ? paint : from.clip }
      placed.set(node.id, from)
    }
    const { x, y } = from
    const box = { left: x, top: y, right: x + item.width, bottom: y + item.height }
    const paint = from.clip === undefined ? box : intersect(box, from.clip)
    return { ...item, x, y, paint: paint.left < paint.right && paint.top < paint.bottom ? paint : null }
  })
}

export function representable(item: Frame, x: number, y: number): boolean {
  return x + item.width > x && y + item.height > y
}

export function snapshotBounds(state: BoardReader): boolean {
  return scene(state).every(item => representable(item, item.x, item.y))
}
