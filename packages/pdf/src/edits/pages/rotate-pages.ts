import { defineEdit, isRefusal, ownData } from '@office/core'
import { Turn, Turned, identify, type ArrangementState } from '../../model/page-arrangement.ts'
import { pageEdit } from '../undo/restore-pages.ts'
const readTurned = ownData(Turned)
export const rotatePages = defineEdit<ArrangementState, ArrangementState>()({
  ...pageEdit,
  name: 'rotatePages',
  role: 'editor',
  says: 'Set absolute clockwise PDF page angles by stable reference while retaining crop boxes and annotations',
  input: Turn,
  stored: Turned,
  example: { ids: ['3 0 R'], angle: 90 },
  resolve: (state, input, context) => {
    const pages = identify(state, context)
    if (isRefusal(pages)) return pages
    return readTurned({
      prior: pages.map(({ id, angle }) => ({ id, angle })),
      ids: input.ids,
      angle: input.angle,
    })
  },
})
