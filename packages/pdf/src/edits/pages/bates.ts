import { defineEdit, isRefusal, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import {
  arrangementReasons,
  arrangeTouches,
  pageProblem,
  identify,
  type ArrangementState,
} from '../../model/page-arrangement.ts'
import type { FurnitureState } from '../../model/page-furniture.ts'
import { BatesInput, BatesUpdate, allocate } from '../../model/bates.ts'
type State = FurnitureState & ArrangementState
export const bates: Edit<State, State, 'bates', z.output<typeof BatesInput>, BatesUpdate> = defineEdit<State, State>()({
  name: 'bates',
  role: 'editor',
  version: 1,
  input: BatesInput,
  stored: BatesUpdate,
  says: 'Assign consecutive Bates labels to selected PDF pages in document order',
  refuses: arrangementReasons,
  example: { pages: 'all', prefix: 'DOC-', start: 1, padding: 6 },
  resolve: (state, input, context) => {
    const pages = identify(state, context)
    return isRefusal(pages) ? pages : allocate(pages, input)
  },
  check: ({ furniture }, change) =>
    furniture === undefined
      ? refuse('unsupported', 'Use an editable source PDF')
      : pageProblem(furniture.check(change)),
  touches: arrangeTouches,
  apply: ({ furniture }, change) => {
    furniture?.apply(change)
    return undoWith(bates, { ...change, append: !change.append })
  },
})
