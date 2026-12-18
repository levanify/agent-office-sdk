import type { ShapeId } from '../model/ids.ts'
import type { PairedSlide } from './paired-slides.ts'
import type { Program } from './saving-program.ts'
import type { SeenShape } from './seen-slide.ts'

export interface Redrawn { readonly names: readonly string[]; readonly by: readonly ShapeId[] }
const isWithin = (inner: SeenShape, outer: SeenShape): boolean => {
  const { place: a } = inner, { place: b } = outer
  if (a === undefined || b === undefined) return false
  const x = a.x + a.width / 2, y = a.y + a.height / 2
  return x >= b.x && x <= b.x + b.width && y >= b.y && y <= b.y + b.height
}
export function redrawnShapes({ shapes, came }: PairedSlide, { keepsItAll }: Program): Redrawn {
  const known = new Set(shapes.map((s) => s.came)), lost = keepsItAll ? [] : shapes.filter((s) => s.came === undefined && s.gave.listed.kind === 'any').map((s) => s.gave)
  if (lost.length === 0) return { names: [], by: [] }
  const ours = came.shapes.filter((s) => !known.has(s.id) && s.view.seat.group === undefined && !came.shapes.some((inside) => known.has(inside.id) && inside.view.seat.group === s.id)), by = ours.filter((s) => lost.some((l) => isWithin(s, l)))
  return { names: lost.filter((l) => by.some((s) => isWithin(s, l))).map((l) => l.view.name), by: by.map((s) => s.id) }
}
