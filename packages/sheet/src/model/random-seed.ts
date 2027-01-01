import { Amount } from '@office/core'
export const seedValue = (draw: number): Amount => Amount.make(draw >>> 0)
