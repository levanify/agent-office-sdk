import { digits15 } from '../model/digits.ts'

export const wholeBelow = (x: number): number => Math.floor(digits15(x))
export const stepsBelow = (x: number, step: number): number => Math.floor(digits15(x / step)) * step
export const stepsAbove = (x: number, step: number): number => Math.ceil(digits15(x / step)) * step
