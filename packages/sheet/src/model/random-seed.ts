import { Schema } from 'effect'
import { Amount } from '@office/core'
export const seedValue = (draw: number): Amount => Schema.decodeUnknownSync(Amount)(draw >>> 0)
