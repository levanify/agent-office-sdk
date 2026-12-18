import type { Instruction, Paint, Recolouring } from '../model/drawing.ts'
import { recolouredInk } from '../pictures/recolour.ts'

export function recolouredMarks(marks: readonly Instruction[], changes: readonly Recolouring[]): readonly Instruction[] {
  const ink = recolouredInk(changes), painted = (paint: Paint): Paint => (paint.kind === 'solid' ? { ...paint, ...ink(paint.colour, paint.opacity) } : { ...paint, stops: paint.stops.map((s) => ({ at: s.at, ...ink(s.colour, s.opacity) })) })
  const changed = (mark: Instruction): Instruction => {
    switch (mark.kind) {
      case 'path': return { ...mark, ...(mark.fill === undefined ? {} : { fill: painted(mark.fill) }), ...(mark.stroke === undefined ? {} : { stroke: { ...mark.stroke, ...ink(mark.stroke.colour, mark.stroke.opacity) } }) }
      case 'glyphs': return { ...mark, ...ink(mark.colour, mark.opacity) }
      case 'clip': case 'group': return { ...mark, inside: mark.inside.map(changed) }
      case 'picture': case 'link': return mark
    }
  }
  return marks.map(changed)
}
export function widened(marks: readonly Instruction[], least: number): readonly Instruction[] {
  const changed = (mark: Instruction): Instruction => {
    if (mark.kind === 'path' && mark.stroke !== undefined && mark.stroke.width < least) return { ...mark, stroke: { ...mark.stroke, width: least } }
    return mark.kind === 'clip' || mark.kind === 'group' ? { ...mark, inside: mark.inside.map(changed) } : mark
  }
  return marks.map(changed)
}
