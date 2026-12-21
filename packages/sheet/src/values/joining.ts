import type { ErrorValue } from '../model/cell.ts'
import type { Desk } from './desk.ts'
import { toText } from './reading.ts'
import { firstFailure } from './samples.ts'
import { longestText } from './text-length.ts'
import { failures, isFailure, type Value } from './value.ts'

export interface Texts {
  readonly texts: readonly string[]
  readonly blanksAfter: number
}
export function textsIn(
  desk: Desk,
  inputs: readonly Value[],
  blanks: 'kept' | 'left out',
): readonly Texts[] | ErrorValue {
  const found: Texts[] = []
  let length = 0
  for (const input of inputs) {
    const block = desk.block(input),
      { filled } = block,
      texts: string[] = []
    const blankTail = filled.rest === null || filled.rest === ''
    const rows = blankTail ? Math.min(block.rows, filled.rows) : block.rows
    const columns = blankTail && blanks === 'left out' ? filled.columns : block.columns
    for (let r = 0; r < rows && length <= longestText; r++)
      for (let c = 0; c < columns && length <= longestText; c++) {
        const value = block.at(r, c)
        if (isFailure(value)) return value
        const text = toText(value)
        length += text.length
        if (blanks === 'kept' || text !== '') texts.push(text)
      }
    if (length > longestText) {
      const error = firstFailure(block)
      if (error !== undefined) return error
    }
    found.push({ texts, blanksAfter: blanks === 'kept' ? (block.rows - rows) * block.columns : 0 })
  }
  return length > longestText ? failures.value : found
}
