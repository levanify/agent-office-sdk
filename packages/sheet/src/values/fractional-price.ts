import { failures } from './value.ts'
import { orNumberError } from './annuity.ts'

export function fractionalPrice(value: number, fraction: number, to: 'decimal' | 'fraction') {
  if (fraction < 0) return failures.number
  const divisor = Math.trunc(fraction)
  if (divisor === 0) return failures.zero
  let scale = 1
  while (scale < divisor) scale *= 10
  const whole = Math.trunc(value), part = value - whole
  return orNumberError(whole + part * (to === 'decimal' ? scale / divisor : divisor / scale))
}
