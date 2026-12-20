import { defineInverse, undoWith, type Inverse } from '@office/core'
import { applyOutline, checkOutline, outlineChange, outlineTouches, type OutlineChange } from '../../model/outline.ts'
import type { Base, BaseReader } from '../../model/records.ts'

export const outlineEdit = Object.freeze({
  version: 1, check: checkOutline, touches: outlineTouches, stored: outlineChange,
  refuses: ['invalid', 'deleted', 'changed_since'] as const,
  apply: (state: Base, edit: OutlineChange) => undoWith(restoreOutline, applyOutline(state, edit)),
})
export const restoreOutline: Inverse<BaseReader, Base, 'restoreOutline', OutlineChange> = defineInverse<BaseReader, Base>()({
  ...outlineEdit, name: 'restoreOutline',
})
