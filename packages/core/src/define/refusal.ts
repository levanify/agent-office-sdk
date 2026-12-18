export const reasons = ['changed_since', 'locked', 'deleted', 'invalid', 'unsupported', 'not_allowed'] as const

class Refused<R extends string> {
  readonly refused: R
  readonly message: string
  readonly tryAgainIn: number | undefined
  constructor(refused: R, message: string, tryAgainIn: number | undefined) {
    this.refused = refused
    this.message = message
    this.tryAgainIn = tryAgainIn
    Object.freeze(this)
  }
}
export type Refusal<R extends string = string> = Refused<R>
export const refuse = <const R extends string>(refused: R, message: string, tryAgainIn?: number): Refusal<R> => new Refused(refused, message, tryAgainIn)
export const isRefusal = (value: unknown): value is Refusal => value instanceof Refused
const kindOf = (value: unknown): string => (typeof value === 'object' && value !== null && 'kind' in value && typeof value.kind === 'string' ? value.kind : typeof value)
export function neverHappens(value: never): never {
  throw new Error(`Unhandled case: ${kindOf(value)}`)
}
export function frozen<T>(value: T): T {
  if (typeof value !== 'object' || value === null || Object.isFrozen(value) || ArrayBuffer.isView(value)) return value
  Object.freeze(value)
  for (const inside of Object.values(value)) frozen(inside)
  return value
}
