import type { Grid } from '../states/viewing.ts'

const read = (at: string): readonly [string, string] => { const [, column = '', row = ''] = /^([A-Z]+)(\d+)$/.exec(at) ?? []; return [column, row] }
export type Way = 'up' | 'down' | 'left' | 'right'
export interface Box { readonly x: number; readonly y: number; readonly width: number; readonly height: number }
export function boxOf({ rows, columns, cells }: Grid, at: string): Box | undefined {
  const [column, row] = read(at), its = cells.find((c) => c.at === at), c = columns.findIndex((l) => l.name === column), r = rows.findIndex((l) => l.name === row), first = columns[c], top = rows[r], last = columns[Math.min(columns.length, c + (its?.across ?? 1)) - 1], low = rows[Math.min(rows.length, r + (its?.down ?? 1)) - 1]
  return first === undefined || top === undefined || last === undefined || low === undefined ? undefined : { x: first.at, y: top.at, width: last.at + last.size - first.at, height: low.at + low.size - top.at }
}
export function beside({ rows, columns }: Grid, at: string, way: Way): string {
  const [column, row] = read(at), step = way === 'up' || way === 'left' ? -1 : 1, along = way === 'left' || way === 'right', c = columns.findIndex((l) => l.name === column), r = rows.findIndex((l) => l.name === row)
  const next = along ? columns[c + step]?.name : column, low = along ? row : rows[r + step]?.name
  return next === undefined || low === undefined ? at : next + low
}
export const firstOf = ({ rows, columns }: Grid): string => `${columns[0]?.name ?? 'A'}${rows[0]?.name ?? '1'}`
