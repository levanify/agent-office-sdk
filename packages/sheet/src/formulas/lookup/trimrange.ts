import { part, spelledOut } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import type { Desk } from '../../values/desk.ts'
import { Block, Range, failed, failures } from '../../values/value.ts'

interface Filled {
  readonly top: number
  readonly bottom: number
  readonly left: number
  readonly right: number
}
function filledIn(desk: Desk, from: Range | Block): Filled | undefined {
  let top = Infinity,
    bottom = -1,
    left = Infinity,
    right = -1
  const take = (value: unknown, down: number, across: number): undefined => {
    if (value === null) return
    top = Math.min(top, down)
    bottom = Math.max(bottom, down)
    left = Math.min(left, across)
    right = Math.max(right, across)
  }
  if (from instanceof Range) desk.visit(from, take)
  else {
    const { rows, columns } = from.filled
    for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) take(from.at(r, c), r, c)
  }
  return bottom < 0 ? undefined : { top, bottom, left, right }
}
const which = (said: number): number | undefined => {
  const whole = Math.trunc(said)
  return whole >= 0 && whole <= 3 ? whole : undefined
}
export const trimrange = defineFunction({
  name: 'TRIMRANGE',
  takes: ['arrays', 'number??', 'number??'],
  least: 1,
  gives: 'range',
  errors: 'swallowed',
  calculate: (desk, given, rows = 3, columns = 3) => {
    if (failed(given)) return given
    const down = which(rows),
      across = which(columns)
    if (down === undefined || across === undefined) return failures.value
    const from = given instanceof Range ? given : spelledOut(desk, desk.block(given)),
      filled = filledIn(desk, from)
    if (filled === undefined) return failures.reference
    const top = down % 2 === 1 ? filled.top : 0,
      bottom = down > 1 ? filled.bottom : from.rows - 1,
      left = across % 2 === 1 ? filled.left : 0,
      right = across > 1 ? filled.right : from.columns - 1
    return part(from, top, left, bottom - top + 1, right - left + 1)
  },
})
