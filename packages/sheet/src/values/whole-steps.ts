import { digits15 } from '../model/digits.ts'

export const wholeBelow = (x: number): number => Math.floor(digits15(x))
export const stepsBelow = (x: number, step: number): number => Math.floor(digits15(x / step)) * step
export const stepsAbove = (x: number, step: number): number => Math.ceil(digits15(x / step)) * step

export function preciseStep(x: number, step: number, direction: 'up' | 'down'): number {
  const size = Math.abs(step)
  if (size === 0 || x === 0) return 0
  return direction === 'up' ? stepsAbove(x, size) : stepsBelow(x, size)
}

export function awayToParity(x: number, parity: 0 | 1): number {
  const whole = Math.ceil(digits15(Math.abs(x)))
  const result = whole % 2 === parity ? whole : whole + 1
  return x < 0 ? -result : result
}
