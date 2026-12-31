import { Schema } from 'effect'
import { defineEdit, isRefusal } from '@office/core'
import { EditPagePictures, contentOf, editedPictures, type ContentState } from '../../model/content-commands.ts'
import { PictureId } from '../../model/page-content.ts'
import { contentEdit } from '../undo/restore-pages.ts'

export const editPagePictures = defineEdit<ContentState, ContentState>()({
  ...contentEdit,
  name: 'editPagePictures',
  says: 'Move, resize, turn, crop, reorder, replace or remove pictures on any PDF page',
  input: EditPagePictures,
  example: {
    revision: 0,
    page: 1,
    pictures: [{ id: Schema.decodeUnknownSync(PictureId)('g_5x3'), angle: 90, order: 'front' }],
  },
  resolve: (state, input, context) => {
    const content = contentOf(state, input.revision, context)
    return isRefusal(content) ? content : editedPictures(content, input, context)
  },
})
