import { record, refuse, type Refusal } from '@office/core'
import { z } from 'zod'

const camera = record({
  center: record({ x: z.number(), y: z.number() }),
  zoom: z.number().positive(), width: z.number().positive(), height: z.number().positive(),
})
export interface WorldPoint { readonly space: 'world'; readonly x: number; readonly y: number }
export interface PixelPoint { readonly space: 'pixel'; readonly x: number; readonly y: number }
export interface Region { readonly left: number; readonly right: number; readonly top: number; readonly bottom: number }
export interface Viewport {
  readonly camera: z.output<typeof camera>
  readonly region: Region
  readonly project: (point: WorldPoint) => PixelPoint | Refusal
  readonly unproject: (point: PixelPoint) => WorldPoint | Refusal
  readonly pan: (delta: PixelPoint) => Viewport | Refusal
  readonly zoomAt: (anchor: PixelPoint, zoom: number) => Viewport | Refusal
}

const invalid = () => refuse('invalid', 'Use finite coordinates and a positive zoom with a representable visible region')
function finite(p: PixelPoint | WorldPoint): boolean { return Number.isFinite(p.x) && Number.isFinite(p.y) }
function point<T extends PixelPoint | WorldPoint>(p: T): T | Refusal {
  return finite(p) ? p : invalid()
}

export function viewport(input: z.input<typeof camera>): Viewport | Refusal {
  const result = camera.safeParse(input)
  if (!result.success) return invalid()
  const { center, width, height, zoom } = result.data
  const cx = width / 2, cy = height / 2
  const left = center.x - cx / zoom, right = center.x + cx / zoom
  const top = center.y - cy / zoom, bottom = center.y + cy / zoom
  if (![left, right, top, bottom].every(Number.isFinite) || left >= right || top >= bottom) return invalid()
  const shift = (dx: number, dy: number, scale: number) =>
    viewport({ width, height, center: { x: center.x + dx, y: center.y + dy }, zoom: scale })
  const view: Viewport = {
    camera: result.data,
    region: Object.freeze({ left, right, top, bottom }),
    project: p => p?.space === 'world' && finite(p) ? point({ space: 'pixel', x: (p.x - center.x) * zoom + cx, y: (p.y - center.y) * zoom + cy }) : invalid(),
    unproject: p => p?.space === 'pixel' && finite(p) ? point({ space: 'world', x: center.x + (p.x - cx) / zoom, y: center.y + (p.y - cy) / zoom }) : invalid(),
    pan: p => p?.space === 'pixel' && finite(p) ? shift(-p.x / zoom, -p.y / zoom, zoom) : invalid(),
    zoomAt: (p, scale) => {
      if (!Number.isFinite(scale) || scale <= 0) return invalid()
      const change = 1 / zoom - 1 / scale
      return p?.space === 'pixel' && finite(p) ? shift((p.x - cx) * change, (p.y - cy) * change, scale) : invalid()
    },
  }
  return Object.freeze(view)
}
