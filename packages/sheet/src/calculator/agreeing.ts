import type { Scalar } from '../model/cell.ts'
import { isFailure } from '../values/value.ts'

const sureDigits = 14
export const sameScalar = (a: Scalar, b: Scalar): boolean =>
  a === b ||
  (isFailure(a) && isFailure(b) && a.error === b.error) ||
  (typeof a === 'number' && typeof b === 'number' && Number.isNaN(a) && Number.isNaN(b))
export const agree = (a: Scalar, b: Scalar): boolean =>
  sameScalar(a, b) ||
  (typeof a === 'number' &&
    typeof b === 'number' &&
    a !== 0 &&
    b !== 0 &&
    (a.toPrecision(sureDigits) === b.toPrecision(sureDigits) ||
      Math.abs(a - b) <= 5e-15 * Math.max(Math.abs(a), Math.abs(b))))
const noise = 1e-9
const ungrouped = (text: string): string => text.replace(/(?<=\d)[, \u00a0\u202f'’](?=\d)/g, '')
export function tellsOfAge({ saved, calculated }: { readonly saved: Scalar; readonly calculated: Scalar }): boolean {
  if (typeof saved === 'number' && typeof calculated === 'number')
    return Math.abs(saved - calculated) > noise * Math.max(1, Math.abs(saved), Math.abs(calculated))
  if (typeof saved === 'string' && typeof calculated === 'string') return ungrouped(saved) !== ungrouped(calculated)
  return !sameScalar(saved, calculated)
}
