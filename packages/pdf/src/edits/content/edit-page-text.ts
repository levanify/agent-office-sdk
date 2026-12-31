import { Schema } from 'effect'
import { defineEdit, isRefusal } from '@office/core'
import { EditPageText, contentOf, editedText, type ContentState } from '../../model/content-commands.ts'
import { LineId } from '../../model/page-content.ts'
import { contentEdit } from '../undo/restore-pages.ts'

export const editPageText = defineEdit<ContentState, ContentState>()({
  ...contentEdit,
  name: 'editPageText',
  says: 'Rewrite, restyle, move or delete lines of text on any PDF page. Text may change length; an empty text deletes the line. A paragraph is several lines that wrap again to its width',
  input: EditPageText,
  example: {
    revision: 0,
    page: 1,
    lines: [{ id: Schema.decodeUnknownSync(LineId)('t_5x0'), text: 'Total: 120', color: '#CC0000' }],
  },
  resolve: (state, input, context) => {
    const content = contentOf(state, input.revision, context)
    return isRefusal(content) ? content : editedText(content, input)
  },
})
