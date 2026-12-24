import { defineEdit, isRefusal } from '@office/core'
import { AddPageText, contentOf, addedText, type ContentState } from '../../model/content-commands.ts'
import { contentEdit } from '../undo/restore-pages.ts'

export const addPageText = defineEdit<ContentState, ContentState>()({
  ...contentEdit,
  name: 'addPageText',
  says: 'Add a wrapped text box to any PDF page, in points from the visible top left, with font, size, color and alignment',
  input: AddPageText,
  example: { revision: 0, page: 1, x: 72, y: 72, width: 200, text: 'Approved', size: 14, bold: true },
  resolve: (state, input, context) => {
    const content = contentOf(state, input.revision, context)
    return isRefusal(content) ? content : addedText(content, input)
  },
})
