import { defineInverse, undoWith, type Inverse } from '@office/core'
import type { Base, BaseReader } from '../../model/records.ts'
import { applyLinks, checkLinks, linkChange, linkTouches, type LinkChange } from '../../model/link-change.ts'

export const relationChange = Object.freeze({
  version: 1, refuses: ['invalid', 'deleted', 'changed_since'] as const, check: checkLinks, touches: linkTouches,
  apply: (state: Base, change: LinkChange) => undoWith(restoreLinks, applyLinks(state, change)),
})
export const restoreLinks: Inverse<BaseReader, Base, 'restoreLinks', LinkChange> = defineInverse<BaseReader, Base>()({
  ...relationChange, name: 'restoreLinks', stored: linkChange,
})
