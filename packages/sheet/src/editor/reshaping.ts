import type { Frame } from '@office/draw'
import type { Edge } from './states/dragging.ts'

export interface Pulled { readonly edge: Edge; readonly keep: boolean; readonly x: number; readonly y: number }
export const inside: Readonly<Edge> = { x: 0, y: 0 }
export const isInsideEdge = ({ x, y }: Edge): boolean => x === 0 && y === 0
const least = 12
const along = (from: number, size: number, edge: Edge['x'], by: number): readonly [number, number] => {
  if (edge === 0) return [from, size]
  if (edge === 1) return [from, Math.max(least, size + by)]
  const next = Math.min(from + size, Math.max(least, size - by))
  return [from + size - next, next]
}
export function reshaped({ x, y, width, height }: Frame, { edge, keep, x: dx, y: dy }: Pulled): Frame {
  if (isInsideEdge(edge)) return { x: Math.max(0, x + dx), y: Math.max(0, y + dy), width, height }
  if (keep && edge.x !== 0 && edge.y !== 0 && width > 0 && height > 0) {
    const grown = Math.abs(dx / width) >= Math.abs(dy / height) ? 1 + dx * edge.x / width : 1 + dy * edge.y / height, room = Math.min(edge.x < 0 ? (x + width) / width : Infinity, edge.y < 0 ? (y + height) / height : Infinity), by = Math.min(room, Math.max(least / Math.min(width, height), grown))
    return { x: edge.x < 0 ? x + width - width * by : x, y: edge.y < 0 ? y + height - height * by : y, width: width * by, height: height * by }
  }
  const [left, wide] = along(x, width, edge.x, dx), [top, high] = along(y, height, edge.y, dy)
  return { x: left, y: top, width: wide, height: high }
}
const edges: readonly (readonly [Edge['x'], Edge['y']])[] = [[-1, -1], [0, -1], [1, -1], [1, 0], [1, 1], [0, 1], [-1, 1], [-1, 0]]
export interface Grip { readonly edge: Edge; readonly x: number; readonly y: number }
export const gripsOf = ({ x, y, width, height }: Frame): readonly Grip[] => edges.filter(([ex, ey]) => (ex !== 0 || width > 40) && (ey !== 0 || height > 40)).map(([ex, ey]) => ({ edge: { x: ex, y: ey }, x: x + width * (ex + 1) / 2, y: y + height * (ey + 1) / 2 }))
export function edgeAt(frame: Frame, x: number, y: number, reach: number): Edge | undefined { return gripsOf(frame).find((g) => Math.abs(g.x - x) <= reach && Math.abs(g.y - y) <= reach)?.edge }
export const edgeCursor = ({ x, y }: Edge): string => (x === 0 && y === 0 ? 'move' : x === 0 ? 'ns-resize' : y === 0 ? 'ew-resize' : x === y ? 'nwse-resize' : 'nesw-resize')
