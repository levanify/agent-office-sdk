import { Amount, isRefusal, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import {
  SetTextBounds,
  BoxUpdate,
  fits,
  sameStory,
  forWriting,
  writable,
  type StoryState,
} from '../../model/text-box.ts'
import { sameStyles } from '../../model/text-style.ts'
import { Target } from '../../model/outline.ts'
import { setTextBox } from './set-text-box.ts'

export const setTextBounds: Edit<StoryState, StoryState, 'setTextBounds', typeof SetTextBounds.Type, BoxUpdate> =
  defineEdit<StoryState, StoryState>()({
    name: 'setTextBounds',
    role: 'editor',
    version: 1,
    input: SetTextBounds,
    stored: BoxUpdate,
    says: 'Move and resize a PDF story within the visible crop, keeping explicit lines or wrapping by character',
    refuses: ['invalid', 'deleted', 'changed_since', 'unsupported'],
    resolve: (source, change, context) => {
      const state = forWriting(source, change.revision, context)
      if (isRefusal(state)) return state
      const { id, box, fit } = change

      const before = state.stories.get(id)
      if (before === undefined) return refuse('deleted', 'That text box no longer exists')
      const after = { ...before, box, fit: fit === 'wrap' ? fit : undefined }
      return { id, before, after }
    },
    check: ({ managed: state }, change) => {
      if (state === undefined) return refuse('unsupported', 'This PDF cannot edit stories')
      const { id, before, after } = change
      const space = state.slots.get(id)
      if (space === undefined || before === null || after === null)
        return refuse('deleted', 'That text box no longer exists')
      if (!sameStory(state.stories.get(id) ?? null, before)) return refuse('changed_since', 'The text box changed')
      if (before.text !== after.text || before.size !== after.size || !sameStyles(before, after))
        return refuse('invalid', 'Moving text must preserve its content and style')
      if (!fits(space, after))
        return refuse('invalid', 'The new box would clip the text or extend outside the visible crop')
      return writable(state, change)
    },
    touches: (_state, { id }) => [{ writes: placeOf(id), what: 'content' }],
    apply: (state, change) => {
      state.managed?.changeBox(change)
      const { id, before, after } = change
      return undoWith(setTextBox, { id, before: after, after: before })
    },
    example: {
      revision: 0,
      id: Schema.decodeUnknownSync(Target)('p_3g0R'),
      box: {
        x: Schema.decodeUnknownSync(Amount)(12),
        y: Schema.decodeUnknownSync(Amount)(10),
        width: Schema.decodeUnknownSync(Amount)(18),
        height: Schema.decodeUnknownSync(Amount)(46),
      },
      fit: 'wrap',
    },
  })
