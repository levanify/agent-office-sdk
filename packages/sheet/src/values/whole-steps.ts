import type { Desk } from './desk.ts'
import { digits15 } from '../model/digits.ts'

export const wholeBelow = (x: number): number => Math.floor(digits15(x))
export function surelyCut(desk: Desk, x: number): number {
  const whole = Math.trunc(x)
  return whole === Math.trunc(digits15(x)) ? whole : desk.onlyExcelKnows()
}
export const stepsBelow = (x: number, step: number): number => Math.floor(digits15(x / step)) * step
export const stepsAbove = (x: number, step: number): number => Math.ceil(digits15(x / step)) * step
