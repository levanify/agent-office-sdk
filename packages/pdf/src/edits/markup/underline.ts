import { defineEdit, undoWith, refuse, type Edit } from '@office/core'
import type { z } from 'zod'
import {
  LineMark,
  MarkUpdate,
  checkMarkup,
  resolveMarkup,
  markupTouches,
  type MarkupState,
} from '../../model/markup.ts'

export const underline: Edit<MarkupState, MarkupState, 'underline', z.infer<typeof LineMark>, MarkUpdate> = defineEdit<
  MarkupState,
  MarkupState
>()({
  name: 'underline',
  role: 'editor',
  version: 1,
  says: 'Underline selected PDF glyphs using the current revision, page, displayed search quads and line style',
  input: LineMark,
  stored: MarkUpdate,
  refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
  resolve: (state, input, context) => resolveMarkup(state, input, 'underline', context),
  check: (state, change) =>
    change.mark.kind === 'underline'
      ? checkMarkup(state, change)
      : refuse('invalid', 'Choose the matching PDF annotation'),
  touches: markupTouches,
  apply: ({ marking }, update) => {
    marking?.apply(update)
    return undoWith(underline, { mark: update.mark, before: update.after, after: update.before })
  },
  example: {
    revision: 0,
    page: 1,
    quads: [[10, 12, 16, 12, 16, 22, 10, 22]],
    style: { color: '#166534', thickness: 1 },
  },
})
