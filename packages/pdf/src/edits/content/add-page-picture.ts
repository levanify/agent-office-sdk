import { defineEdit, isRefusal } from '@office/core'
import { AddPagePicture, contentOf, addedPicture, type ContentState } from '../../model/content-commands.ts'
import { contentEdit } from '../undo/restore-pages.ts'

export const addPagePicture = defineEdit<ContentState, ContentState>()({
  ...contentEdit,
  name: 'addPagePicture',
  says: 'Place an uploaded JPEG or PNG on any PDF page, in points from the visible top left',
  input: AddPagePicture,
  example: { revision: 0, page: 1, box: { x: 72, y: 72, width: 120, height: 80 }, asset: 'logo.png' },
  resolve: (state, input, context) => {
    const content = contentOf(state, input.revision, context)
    return isRefusal(content) ? content : addedPicture(content, input, context)
  },
})
