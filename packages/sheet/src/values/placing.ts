import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { Chosen, LineIndex } from './line-index.ts'
import { criterion, type Judge } from './criteria.ts'
import type { Desk } from './desk.ts'
import { failures, type Range } from './value.ts'

export interface Condition { readonly range: Range; readonly wanted: Scalar }
export interface Judged extends Condition { readonly judge: Judge }
interface Placed { readonly index: LineIndex; readonly chosen: Chosen; readonly start: number }
export interface Reach { readonly rows: number; readonly columns: number }
export const sameShape = (from: Range, conditions: readonly Condition[]): boolean => conditions.every(({ range }) => range.rows === from.rows && range.columns === from.columns)
export function judged(desk: Desk, conditions: readonly Condition[]): readonly [Judged, ...readonly Judged[]] | ErrorValue {
  const [first, ...others] = conditions.map((condition): Judged => ({ ...condition, judge: criterion(condition.wanted, desk.date1904) }))
  return first === undefined || !sameShape(first.range, others) ? failures.value : [first, ...others]
}
function fromIndexes(desk: Desk, asked: readonly Judged[]): { readonly places: readonly Placed[]; readonly rest: readonly Judged[] } {
  const places: Placed[] = []
  for (const [i, { range, judge }] of asked.entries()) {
    const index = desk.indexed(range), { start } = range
    if (index === undefined) return { places, rest: asked.slice(i) }
    const chosen = index.choose(judge), at = places.findIndex((p) => p.index === index && p.start === start), same = places[at], both = same === undefined ? undefined : index.both(same.chosen, chosen)
    if (both === undefined) places.push({ index, chosen, start }); else places[at] = { index, chosen: both, start }
  }
  return { places, rest: [] }
}
export function eachPlace(desk: Desk, asked: readonly [Judged, ...readonly Judged[]], reach: Reach, take: (down: number, right: number) => boolean): void {
  const [first, ...others] = asked, { range } = first, blanksToo = first.judge.fits(null), rows = blanksToo ? Math.min(range.rows, reach.rows) : range.rows, columns = blanksToo ? Math.min(range.columns, reach.columns) : range.columns
  const fit = (more: readonly Judged[], down: number, right: number): boolean => { for (const o of more) if (!o.judge.fits(desk.read(o.range, down, right))) return false; return true }
  const { places, rest } = fromIndexes(desk, asked), length = rows * columns, size = ({ index, chosen }: Placed): number => chosen.count + (chosen.empties ? Math.max(0, length - index.filled) : 0), [rarest, ...more] = [...places].sort((a, b) => size(a) - size(b))
  if (rarest !== undefined) rarest.index.each(rarest.chosen, rarest.start, rarest.start + length - 1, (place) => {
    const along = place - rarest.start, down = range.columns === 1 ? along : 0, right = along - down
    for (let i = 0; i < more.length; i++) { const other = more[i]; if (other !== undefined && !other.index.has(other.chosen, other.start + along)) return true }
    return !fit(rest, down, right) || take(down, right)
  })
  else if (blanksToo) { for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) if (fit(asked, r, c) && !take(r, c)) return }
  else desk.visit(range, (value, down, right) => !first.judge.fits(value) || !fit(others, down, right) || take(down, right))
}
