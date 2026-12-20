import { lastingNumber, lastingText, record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'
import { objectId } from './spatial-index.ts'
import type { Connector } from './connector.ts'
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
export interface BoardReader { readonly edges: ReadonlyMap<Connector['id'], Connector>; readonly title: string; readonly frames: ReadonlyMap<FrameId, Frame>; readonly children: ReadonlyMap<FrameId, ReadonlySet<FrameId>> }
export class Board implements BoardReader {
  readonly title: string
  readonly #edges = new Map<Connector['id'], Connector>()
  get edges(): ReadonlyMap<Connector['id'], Connector> { return this.#edges }
  connect(edge: Connector): void { this.#edges.set(edge.id, edge) }
  disconnect(id: Connector['id']): void { this.#edges.delete(id) }
  readonly #frames = new Map<FrameId, Frame>()
  readonly #children = new Map<FrameId, Set<FrameId>>()
  constructor(title: string, frames: readonly Frame[]) {
    this.title = title
    for (const item of frames) this.put(item)
  }
  get frames(): ReadonlyMap<FrameId, Frame> { return this.#frames }
  get children(): ReadonlyMap<FrameId, ReadonlySet<FrameId>> { return this.#children }
  put(item: Frame): void {
    if (this.#frames.get(item.id)?.parent !== item.parent) {
      this.#unlink(item.id)
      if (item.parent !== null) {
        const siblings = this.#children.get(item.parent) ?? new Set<FrameId>()
        siblings.add(item.id)
        this.#children.set(item.parent, siblings)
      }
    }
    this.#frames.set(item.id, item)
  }
  #unlink(id: FrameId): void {
    const parent = this.#frames.get(id)?.parent
    if (parent === undefined || parent === null) return
    const siblings = this.#children.get(parent)
    siblings?.delete(id)
    if (siblings?.size === 0) this.#children.delete(parent)
  }
  remove(id: FrameId): void {
    this.#unlink(id)
    this.#frames.delete(id)
  }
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

export function subtreeSize(state: BoardReader, item: Frame, x: number, y: number): number | undefined {
  const pending = [{ item, x, y }]
  let count = 0
  for (const current of pending) {
    if (current.x + current.item.width <= current.x || current.y + current.item.height <= current.y) return undefined
    count++
    for (const id of state.children.get(current.item.id) ?? []) {
      const child = state.frames.get(id)
      if (child === undefined) return undefined
      pending.push({ item: child, x: current.x + child.x, y: current.y + child.y })
    }
  }
  return count
}

export function validTree(state: BoardReader): boolean {
  let reached = 0
  for (const root of state.frames.values()) {
    if (root.parent !== null) continue
    const count = subtreeSize(state, root, root.x, root.y)
    if (count === undefined) return false
    reached += count
  }
  return reached === state.frames.size
}
