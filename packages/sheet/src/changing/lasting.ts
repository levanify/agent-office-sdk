import { Amount, UserText, trusted } from '@office/core'
import { Schema } from 'effect'
import { errorsInFiles, type Result, type Scalar, type Typed } from '../model/cell.ts'
import type { Content } from './step.ts'

type LastingScalar = NonNullable<Content['typed']> | null
type LastingResult = NonNullable<Content['result']>
export const amount: (n: number) => typeof Amount.Type = trusted(Amount)
export const words = (text: string): UserText => Schema.decodeUnknownSync(UserText)(text)
export const lastingScalar = (value: Typed): LastingScalar =>
  typeof value === 'number' ? amount(value) : typeof value === 'string' ? words(value) : value
export const writtenDown = (value: Scalar): LastingScalar =>
  typeof value === 'object' && value !== null && !errorsInFiles.has(value.error)
    ? { error: '#VALUE!' }
    : lastingScalar(value)
export function lastingResult(result: Result): LastingResult {
  switch (result.state) {
    case 'calculated':
    case 'saved':
      return { state: result.state, value: lastingScalar(result.value) }
    case 'may_be_old':
    case 'out_of_date':
      return { state: result.state, lastKnown: lastingScalar(result.lastKnown) }
    case 'missing':
      return result
  }
}
export const without = (value: object | undefined): object =>
  Object.fromEntries([...new Map<string, unknown>(Object.entries(value ?? {}))].filter(([, v]) => v !== undefined))
