import { lower } from '@office/draw'
import type { ErrorValue } from '../model/cell.ts'
import { endsInBlanks, spelledOut } from './block-parts.ts'
import type { Desk } from './desk.ts'
import { toText } from './reading.ts'
import { isFailure, type Value } from './value.ts'

export interface Cut {
  readonly at: number
  readonly length: number
}
export function delimitersIn(desk: Desk, given: Value): readonly string[] | ErrorValue {
  const found: string[] = [],
    block = spelledOut(desk, desk.block(given))
  if (endsInBlanks(block)) found.push('')
  for (const value of block.filled.values) {
    if (isFailure(value)) return value
    found.push(toText(value))
  }
  return found
}
export function cutsIn(desk: Desk, given: string, delimiters: readonly string[], anyCase: boolean): readonly Cut[] {
  const text = anyCase ? lower(given) : given,
    wanted = new Set(anyCase ? delimiters.map(lower) : delimiters),
    cuts: Cut[] = []
  wanted.delete('')
  const lengths = [...new Set(Array.from(wanted, (d) => d.length))]
  desk.spend((text.length * lengths.length + delimiters.length) / 8)
  for (let at = 0; at < text.length;) {
    const [length, ...others] = lengths.filter((l) => at + l <= text.length && wanted.has(text.slice(at, at + l)))
    if (others.length > 0) return desk.onlyExcelKnows()
    if (length === undefined) {
      at++
      continue
    }
    cuts.push({ at, length })
    at += length
  }
  return cuts
}
export function chosenCut(
  desk: Desk,
  text: string,
  delimiters: readonly string[],
  options: { readonly which: number; readonly anyCase: boolean; readonly endCounts: boolean },
): Cut | undefined {
  const { which, endCounts } = options
  if (delimiters.includes('')) return { at: which > 0 ? 0 : text.length, length: 0 }
  const cuts = cutsIn(desk, text, delimiters, options.anyCase),
    place = which > 0 ? which - 1 : cuts.length + which
  return (
    cuts[place] ??
    (endCounts && which > 0 && place === cuts.length
      ? { at: text.length, length: 0 }
      : endCounts && which < 0 && place === -1
        ? { at: 0, length: 0 }
        : undefined)
  )
}
