import { defineInverse, undoWith, type Inverse } from '@office/core'
import { ContentStep } from '../../model/page-content.ts'
import {
  PagePatch,
  arrangementReasons,
  arrangeTouches,
  checkArrangement,
  type ArrangementState,
  type Transition,
} from '../../model/page-arrangement.ts'
export const pageEdit = Object.freeze({
  version: 1,
  refuses: arrangementReasons,
  touches: arrangeTouches,
  check: checkArrangement,
  apply: (state: ArrangementState, step: Transition) => {
    if (state.arrangement === undefined) throw Error('Missing PDF page order')
    return undoWith(restorePages, state.arrangement.apply(step))
  },
})
export const contentEdit = Object.freeze({ ...pageEdit, role: 'editor', stored: ContentStep } as const)
export const restorePages: Inverse<ArrangementState, ArrangementState, 'restorePages', PagePatch> = defineInverse<
  ArrangementState,
  ArrangementState
>()({ ...pageEdit, name: 'restorePages', stored: PagePatch })
