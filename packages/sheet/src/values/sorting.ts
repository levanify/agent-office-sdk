import { compareText } from '@office/draw'
import type { Scalar } from '../model/cell.ts'
import { isFailure } from './value.ts'

export interface SortLevel { readonly at: (index: number) => Scalar; readonly order: number }
const rank = (value: Scalar): number => typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : typeof value === 'boolean' ? 2 : 3
function inOrder(a: Scalar, b: Scalar, order: number): number {
  if (a === null || b === null) return Number(a === null) - Number(b === null)
  const gap = rank(a) - rank(b)
  if (gap !== 0 || isFailure(a) || isFailure(b)) return gap * order
  return (typeof a === 'string' && typeof b === 'string' ? compareText(a, b) : Number(a) - Number(b)) * order
}
export const sortedPlaces = (count: number, levels: readonly SortLevel[]): readonly number[] => Array.from({ length: count }, (_, i) => i).sort((a, b) => {
  for (const { at, order } of levels) { const gap = inOrder(at(a), at(b), order); if (gap !== 0) return gap }
  return a - b
})
