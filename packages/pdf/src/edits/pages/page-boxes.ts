import { Schema } from 'effect'
import { defineEdit, isRefusal } from '@office/core'
import { Boxed, Boxes, identify, type ArrangementState } from '../../model/page-arrangement.ts'
import { pageEdit } from '../undo/restore-pages.ts'
export const pageBoxes = defineEdit<ArrangementState, ArrangementState>()({
  ...pageEdit,
  name: 'pageBoxes',
  role: 'editor',
  says: 'Set physical PDF page boxes, visible crop and unit scale without redacting content',
  input: Boxes,
  stored: Boxed,
  example: { ids: ['3 0 R'], media: [0, 0, 612, 792], crop: [36, 36, 576, 756], scale: 1 },
  resolve: (state, input, context) => {
    const pages = identify(state, context)
    if (isRefusal(pages)) return pages
    return Schema.decodeUnknownSync(Boxed)({ ...input, prior: pages.map(({ id, angle }) => ({ id, angle })) })
  },
})
