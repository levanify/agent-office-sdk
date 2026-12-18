import type { Scalar } from '../model/cell.ts'
import { isFailure } from '../values/value.ts'

const sureDigits = 14
export const sameScalar = (a: Scalar, b: Scalar): boolean => a === b || isFailure(a) && isFailure(b) && a.error === b.error || typeof a === 'number' && typeof b === 'number' && Number.isNaN(a) && Number.isNaN(b)
export const agree = (a: Scalar, b: Scalar): boolean => sameScalar(a, b) || typeof a === 'number' && typeof b === 'number' && a !== 0 && b !== 0 && (a.toPrecision(sureDigits) === b.toPrecision(sureDigits) || Math.abs(a - b) <= 5e-15 * Math.max(Math.abs(a), Math.abs(b)))
