import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { Chosen, ColumnIndex } from './column-index.ts'
import { criterion, type Judge } from './criteria.ts'
import type { Desk } from './desk.ts'
import { failures, type Range } from './value.ts'

export interface Condition { readonly range: Range; readonly wanted: Scalar }
export interface Judged extends Condition { readonly judge: Judge }
interface Placed { readonly index: ColumnIndex; readonly chosen: Chosen; readonly above: number }
export interface Reach { readonly rows: number; readonly columns: number }
export const sameShape = (from: Range, conditions: readonly Condition[]): boolean => conditions.every(({ range }) => range.rows === from.rows && range.columns === from.columns)
export function judged(desk: Desk, conditions: readonly Condition[]): readonly [Judged, ...readonly Judged[]] | ErrorValue {
  const [first, ...others] = conditions.map((condition): Judged => ({ ...condition, judge: criterion(condition.wanted, desk.date1904) }))
  return first === undefined || !sameShape(first.range, others) ? failures.value : [first, ...others]
}
function fromIndexes(desk: Desk, asked: readonly Judged[]): { readonly places: readonly Placed[]; readonly rest: readonly Judged[] } {
  const places: Placed[] = []
  for (const [i, { range, judge }] of asked.entries()) {
    const index = desk.indexed(range), above = range.fromRow
    if (index === undefined) return { places, rest: asked.slice(i) }
    const chosen = index.choose(judge), at = places.findIndex((p) => p.index === index && p.above === above), same = places[at], both = same === undefined ? undefined : index.both(same.chosen, chosen)
    if (both === undefined) places.push({ index, chosen, above }); else places[at] = { index, chosen: both, above }
  }
  return { places, rest: [] }
}
export function eachPlace(desk: Desk, asked: readonly [Judged, ...readonly Judged[]], reach: Reach, take: (down: number, right: number) => boolean): void {
  const [first, ...others] = asked, { range } = first, { rows, columns } = range, blanksToo = first.judge.fits(null), tall = blanksToo ? Math.min(rows, reach.rows) : rows
  const fit = (more: readonly Judged[], down: number, right: number): boolean => { for (const o of more) if (!o.judge.fits(desk.read(o.range, down, right))) return false; return true }
  const { places, rest } = fromIndexes(desk, asked), size = ({ index, chosen }: Placed): number => chosen.count + (chosen.empties ? Math.max(0, tall - index.filled) : 0), [rarest, ...more] = [...places].sort((a, b) => size(a) - size(b))
  if (rarest !== undefined) rarest.index.each(rarest.chosen, rarest.above, rarest.above + tall - 1, (row) => {
    const down = row - rarest.above
    for (let i = 0; i < more.length; i++) { const other = more[i]; if (other !== undefined && !other.index.has(other.chosen, other.above + down)) return true }
    return !fit(rest, down, 0) || take(down, 0)
  })
  else if (blanksToo) { for (let r = 0; r < tall; r++) for (let c = 0; c < Math.min(columns, reach.columns); c++) if (fit(asked, r, c) && !take(r, c)) return }
  else desk.visit(range, (value, down, right) => !first.judge.fits(value) || !fit(others, down, right) || take(down, right))
}
