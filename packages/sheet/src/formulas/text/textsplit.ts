import { largest } from '../../model/extremes.ts'
import type { ErrorValue, Scalar } from '../../model/cell.ts'
import { made } from '../../values/block-parts.ts'
import { defineFunction } from '../../values/define-function.ts'
import { cutsIn, delimitersIn } from '../../values/delimiters.ts'
import type { Desk } from '../../values/desk.ts'
import { failures, type Value } from '../../values/value.ts'

interface How { readonly anyCase: boolean; readonly skips: boolean }
function pieces(desk: Desk, text: string, delimiters: readonly string[] | undefined, { anyCase, skips }: How): readonly string[] {
  const found: string[] = []
  let from = 0
  for (const cut of delimiters === undefined ? [] : cutsIn(desk, text, delimiters, anyCase)) { found.push(text.slice(from, cut.at)); from = cut.at + cut.length }
  const all = [...found, text.slice(from)]
  return skips ? all.filter((piece) => piece !== '') : all
}
const given = (desk: Desk, from: Value | undefined): readonly string[] | ErrorValue | undefined => {
  const found = from === undefined ? undefined : delimitersIn(desk, from)
  return found === undefined || 'error' in found || !found.includes('') ? found : failures.value
}
export const textsplit = defineFunction({
  name: 'TEXTSPLIT', takes: ['text', 'arrays??', 'arrays??', 'truth?', 'truth?', 'value??'], least: 2, gives: 'block', errors: 'swallowed',
  calculate: (desk, text, acrossGiven, downGiven, skips = false, anyCase = false, instead = failures.missing) => {
    const across = given(desk, acrossGiven), down = given(desk, downGiven), how = { anyCase, skips }
    if (across === undefined && down === undefined) return failures.value
    if (across !== undefined && 'error' in across) return across
    if (down !== undefined && 'error' in down) return down
    const rows = pieces(desk, text, down, how).map((line) => pieces(desk, line, across, how)), columns = largest(rows.map((r) => r.length), 0)
    return columns === 0 ? failures.calculation : made(desk, rows.length, columns, (r, c): Scalar => rows[r]?.[c] ?? instead)
  },
})
