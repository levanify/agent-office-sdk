import { lower } from '@office/draw'
import type { ErrorValue } from '../model/cell.ts'
import { spelledOut } from './block-parts.ts'
import type { Desk } from './desk.ts'
import { toText } from './reading.ts'
import { isFailure, type Value } from './value.ts'

export interface Cut { readonly at: number; readonly length: number }
export function delimitersIn(desk: Desk, given: Value): readonly string[] | ErrorValue {
  const found: string[] = []
  for (const value of spelledOut(desk, desk.block(given)).filled.values) { if (isFailure(value)) return value; found.push(toText(value)) }
  return found
}
export function cutsIn(desk: Desk, given: string, delimiters: readonly string[], anyCase: boolean): readonly Cut[] {
  const text = anyCase ? lower(given) : given, wanted = anyCase ? delimiters.map(lower) : delimiters, cuts: Cut[] = []
  for (let at = 0; at < text.length;) {
    const lengths = new Set(wanted.filter((d) => d !== '' && text.startsWith(d, at)).map((d) => d.length)), [length] = lengths
    if (lengths.size > 1) return desk.onlyExcelKnows()
    if (length === undefined) { at++; continue }
    cuts.push({ at, length })
    at += length
  }
  return cuts
}
export function chosenCut(desk: Desk, text: string, delimiters: readonly string[], options: { readonly which: number; readonly anyCase: boolean; readonly endCounts: boolean }): Cut | undefined {
  const { which, endCounts } = options
  if (delimiters.includes('')) return { at: which > 0 ? 0 : text.length, length: 0 }
  const cuts = cutsIn(desk, text, delimiters, options.anyCase), place = which > 0 ? which - 1 : cuts.length + which
  return cuts[place] ?? (endCounts && which > 0 && place === cuts.length ? { at: text.length, length: 0 } : endCounts && which < 0 && place === -1 ? { at: 0, length: 0 } : undefined)
}
