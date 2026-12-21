import type { Scalar } from '../model/cell.ts'
import { toText } from './reading.ts'
import { isFailure } from './value.ts'

export function renderedValue(value: Scalar, strict: boolean): string {
  if (isFailure(value)) return value.error
  if (strict && typeof value === 'string') return '"' + value.replaceAll('"', '""') + '"'
  return toText(value)
}
