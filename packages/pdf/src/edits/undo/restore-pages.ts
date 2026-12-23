import { defineInverse, undoWith, type Inverse } from '@office/core'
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
export const restorePages: Inverse<ArrangementState, ArrangementState, 'restorePages', PagePatch> = defineInverse<
  ArrangementState,
  ArrangementState
>()({ ...pageEdit, name: 'restorePages', stored: PagePatch })
