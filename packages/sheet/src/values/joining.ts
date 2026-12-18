import type { ErrorValue } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { toText } from './reading.ts'
import { isFailure, type Value } from './value.ts'

export interface Texts { readonly texts: readonly string[]; readonly blanksAfter: number }
export function textsIn(desk: Desk, inputs: readonly Value[], blanks: 'kept' | 'left out'): readonly Texts[] | ErrorValue {
  const found: Texts[] = []
  for (const input of inputs) {
    const block = desk.block(input), { filled } = block, whole = filled.columns === block.columns || blanks === 'left out', texts: string[] = []
    const rows = Math.min(block.rows, filled.rest === null ? filled.rows : block.rows), columns = whole ? filled.columns : block.columns
    for (let r = 0; r < rows; r++) for (let c = 0; c < columns; c++) {
      const value = block.at(r, c)
      if (isFailure(value)) return value
      const text = toText(value)
      if (blanks === 'kept' || text !== '') texts.push(text)
    }
    found.push({ texts, blanksAfter: blanks === 'kept' ? (block.rows - rows) * block.columns : 0 })
  }
  return found
}
