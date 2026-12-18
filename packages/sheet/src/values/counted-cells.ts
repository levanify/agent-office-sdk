import { addAll } from '../model/extremes.ts'
import type { ErrorValue, Scalar } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { Range, Several, failed, failures, isFailure, type Value } from './value.ts'

export interface LeavesOut { readonly totals: boolean; readonly hidden: boolean; readonly filtered: 'yes' | 'nobody knows'; readonly errors: boolean }
export function rangesOf(inputs: readonly Value[]): readonly Range[] | ErrorValue {
  const found: Range[] = []
  for (const input of inputs) {
    if (failed(input)) return input
    const ranges = input instanceof Range ? [input] : input instanceof Several ? input.ranges : []
    if (ranges.length === 0 || ranges.some((r) => r.sheet !== ranges[0]?.sheet)) return failures.value
    addAll(found, ranges)
  }
  return found
}
export function countedIn(desk: Desk, ranges: readonly Range[], out: LeavesOut): readonly Scalar[] {
  const found: Scalar[] = []
  for (const range of ranges) {
    let row = -1, leaves = false
    desk.visit(range, (value, down, right) => {
      const facts = value === null ? undefined : desk.about(range, down, right)
      if (facts === undefined) return undefined
      if (down !== row) {
        row = down
        if (facts.rowHidden === 'by a filter' && out.filtered === 'nobody knows' && !out.hidden) return desk.onlyExcelKnows()
        leaves = facts.rowHidden === 'by a filter' || out.hidden && facts.rowHidden === 'by hand'
      }
      if (!leaves && !(out.errors && isFailure(value)) && !(out.totals && facts.isTotal)) found.push(value)
      return undefined
    })
  }
  return found
}
