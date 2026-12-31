import { defineEdit, isRefusal, ownData } from '@office/core'
import { Move, Moved, identify, type ArrangementState } from '../../model/page-arrangement.ts'
import { pageEdit } from '../undo/restore-pages.ts'
const readMoved = ownData(Moved)
export const movePages = defineEdit<ArrangementState, ArrangementState>()({
  ...pageEdit,
  name: 'movePages',
  role: 'editor',
  says: 'Move selected PDF pages in request order before a stable page reference or to the end while retaining destinations',
  input: Move,
  stored: Moved,
  example: { ids: ['3 0 R'], before: null },
  resolve: (state, input, context) => {
    const pages = identify(state, context)
    if (isRefusal(pages)) return pages
    return readMoved({
      prior: pages.map(({ id, angle }) => ({ id, angle })),
      ids: input.ids,
      before: input.before,
    })
  },
})
