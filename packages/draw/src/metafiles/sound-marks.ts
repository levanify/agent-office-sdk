import type { Instruction, Paint, Stroke } from '../model/drawing.ts'

const furthest = 1e9, smallestDash = 0.001
const fine = (...numbers: readonly number[]): boolean => numbers.every((n) => Math.abs(n) <= furthest)
const finePaint = (paint: Paint | undefined): boolean => paint === undefined || paint.kind === 'solid' || (paint.kind === 'linear' ? fine(...paint.from, ...paint.to) : fine(...paint.centre, paint.radius))
function soundStroke({ dash, ...stroke }: Stroke): Stroke {
  return dash === undefined || !fine(...dash) || dash.some((n) => n < 0) || !dash.some((n) => n > smallestDash) ? stroke : { ...stroke, dash: dash.map((n) => Math.max(smallestDash, n)) }
}
export function soundMark(mark: Instruction): Instruction | undefined {
  switch (mark.kind) {
    case 'path': return finePaint(mark.fill) && fine(mark.stroke?.width ?? 0) ? mark.stroke?.dash === undefined ? mark : { ...mark, stroke: soundStroke(mark.stroke) } : undefined
    case 'glyphs': return fine(mark.size) && mark.glyphs.every((g) => fine(g.x, g.y, g.advance)) ? mark : undefined
    case 'picture': return fine(mark.frame.x, mark.frame.y, mark.frame.width, mark.frame.height) ? mark : undefined
    case 'group': return fine(...mark.matrix) ? { ...mark, inside: soundMarks(mark.inside) } : undefined
    case 'clip': return { ...mark, inside: soundMarks(mark.inside) }
    case 'link': return mark
  }
}
export const soundMarks = (marks: readonly Instruction[]): readonly Instruction[] => marks.flatMap((mark) => soundMark(mark) ?? [])
