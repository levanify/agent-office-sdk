import * as Schema from 'effect/Schema'
import { localCell } from './sheet-address.ts'
export const spillBlocker = Schema.optional(localCell).annotate({
  description: 'First cell in this sheet blocking the array, in A1 notation',
})
