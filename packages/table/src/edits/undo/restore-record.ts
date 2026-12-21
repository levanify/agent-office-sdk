import { defineInverse, undoWith, type Inverse } from '@office/core'
import type { Base, BaseReader } from '../../model/records.ts'
import { applyRecord, change, checkRecord, recordTouches, type Change } from '../../model/record-change.ts'

export const recordChange = Object.freeze({
  version: 1, check: checkRecord, touches: recordTouches,
  refuses: ['invalid', 'deleted', 'changed_since'] as const,
  apply: (state: Base, edit: Change) => undoWith(restoreRecord, applyRecord(state, edit)),
})
export const restoreRecord: Inverse<BaseReader, Base, 'restoreRecord', Change> = defineInverse<BaseReader, Base>()({
  ...recordChange, name: 'restoreRecord', stored: change,
})
