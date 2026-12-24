import { defineEdit, isRefusal } from '@office/core'
import { ReplacePageText, contentOf, replacedText, type ContentState } from '../../model/content-commands.ts'
import { identify } from '../../model/page-arrangement.ts'
import { contentEdit } from '../undo/restore-pages.ts'

export const replacePageText = defineEdit<ContentState, ContentState>()({
  ...contentEdit,
  name: 'replacePageText',
  says: 'Replace words everywhere on the chosen pages of a PDF, with text of any length',
  input: ReplacePageText,
  example: { revision: 0, query: 'draft', replacement: 'final' },
  resolve: (state, input, context) => {
    const content = contentOf(state, input.revision, context)
    if (isRefusal(content)) return content
    const pages = identify(state, context)
    return isRefusal(pages) ? pages : replacedText(content, input, pages.length)
  },
})
