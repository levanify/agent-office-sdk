import type { Desk } from './desk.ts'
import type { Value } from './value.ts'

const usualLength = 256,
  lettersInOneStep = 16
export function weighed<T extends Value>(desk: Pick<Desk, 'spend'>, value: T): T {
  if (typeof value === 'string' && value.length > usualLength) desk.spend(value.length / lettersInOneStep)
  return value
}
