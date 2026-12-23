import { defineEdit, undoWith, refuse, type Edit } from '@office/core'
import type { z } from 'zod'
import {
  Highlight,
  MarkUpdate,
  checkMarkup,
  resolveMarkup,
  markupTouches,
  type MarkupState,
} from '../../model/markup.ts'

export const highlight: Edit<MarkupState, MarkupState, 'highlight', z.infer<typeof Highlight>, MarkUpdate> = defineEdit<
  MarkupState,
  MarkupState
>()({
  name: 'highlight',
  role: 'editor',
  version: 1,
  says: 'Highlight selected PDF glyphs using the current revision, page, displayed search quads and RGB color',
  input: Highlight,
  stored: MarkUpdate,
  refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
  resolve: (state, input, context) => resolveMarkup(state, input, 'highlight', context),
  check: (state, change) =>
    change.mark.kind === 'highlight'
      ? checkMarkup(state, change)
      : refuse('invalid', 'Choose the matching PDF annotation'),
  touches: markupTouches,
  apply: ({ marking }, update) => {
    marking?.apply(update)
    return undoWith(highlight, { mark: update.mark, before: update.after, after: update.before })
  },
  example: { revision: 0, page: 1, quads: [[10, 12, 16, 12, 16, 22, 10, 22]], color: '#FFD94A' },
})
