import type { Frame } from '@office/draw'
import type { Scrolled } from '@office/draw/editor'
import type { Point } from './states/dragging.ts'

export interface Stage { readonly width: number; readonly height: number; readonly scale: number; readonly x: number; readonly y: number; readonly wide: number; readonly high: number; readonly sharpness: number }
export interface StageAsk { readonly room: Scrolled; readonly size: { readonly width: number; readonly height: number }; readonly zoom: number | 'fit'; readonly sharpness: number }
const edge = 28, above = 36, pixelsPerPoint = 96 / 72
export const leastZoom = 0.1
export const mostZoom = 6

export function stageOf({ room, size, zoom, sharpness }: StageAsk): Stage {
  const fit = Math.max(0.02, Math.min((room.width - 2 * edge) / size.width, (room.height - 2 * above) / size.height)), scale = zoom === 'fit' ? fit : zoom * pixelsPerPoint
  const wide = Math.max(room.width, Math.ceil(size.width * scale + 2 * edge)), high = Math.max(room.height, Math.ceil(size.height * scale + 2 * above)), whole = (n: number): number => Math.round(n * sharpness) / sharpness
  return { width: room.width, height: room.height, scale, x: whole((wide - size.width * scale) / 2 - room.x), y: whole((high - size.height * scale) / 2 - room.y), wide, high, sharpness }
}
export const zoomOf = ({ scale }: Pick<Stage, 'scale'>): number => scale / pixelsPerPoint
export const toSlide = ({ x, y, scale }: Stage, at: Point): Point => ({ x: (at.x - x) / scale, y: (at.y - y) / scale })
export const toScreen = ({ x, y, scale }: Stage, at: Point): Point => ({ x: at.x * scale + x, y: at.y * scale + y })
export const frameOnStage = ({ x, y, scale }: Stage, f: Frame): Frame => ({ x: f.x * scale + x, y: f.y * scale + y, width: f.width * scale, height: f.height * scale })
export function scrollForZoom(stage: Stage, size: { readonly width: number; readonly height: number }, scale: number, at: Point): Point {
  const on = toSlide(stage, at), wide = Math.max(stage.width, size.width * scale + 2 * edge), high = Math.max(stage.height, size.height * scale + 2 * above)
  return { x: Math.max(0, (wide - size.width * scale) / 2 + on.x * scale - at.x), y: Math.max(0, (high - size.height * scale) / 2 + on.y * scale - at.y) }
}
export function scrollToSee(stage: Stage, room: Scrolled, frame: Frame): Point | undefined {
  const on = frameOnStage(stage, frame), gap = 16, along = (from: number, long: number, within: number): number => (from < gap ? from - gap : from + long > within - gap ? Math.min(from - gap, from + long - within + gap) : 0)
  const x = along(on.x, on.width, stage.width), y = along(on.y, on.height, stage.height)
  return x === 0 && y === 0 ? undefined : { x: room.x + x, y: room.y + y }
}
