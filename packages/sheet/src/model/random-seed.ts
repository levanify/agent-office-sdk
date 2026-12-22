import { Amount } from '@office/core'
export const seedValue = (draw: number): Amount => Amount.parse(draw >>> 0)
