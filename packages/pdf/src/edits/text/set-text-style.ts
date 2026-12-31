import { Amount, isRefusal, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import { Schema } from 'effect'
import { BoxUpdate, sameStory, forWriting, writable, type StoryState } from '../../model/text-box.ts'
import { Ink, overwrite, SetTextStyle } from '../../model/text-style.ts'
import { Target } from '../../model/outline.ts'
import { setTextBox } from './set-text-box.ts'

export const setTextStyle: Edit<StoryState, StoryState, 'setTextStyle', typeof SetTextStyle.Type, BoxUpdate> =
  defineEdit<StoryState, StoryState>()({
    name: 'setTextStyle',
    role: 'editor',
    version: 1,
    input: SetTextStyle,
    stored: BoxUpdate,
    says: 'Set Courier weight and RGB color within one PDF line at zero-based offsets, excluding the end',
    refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
    resolve: (source, change, context) => {
      const state = forWriting(source, change.revision, context)
      if (isRefusal(state)) return state
      const { id, start, end, font, weight, color } = change

      const before = state.stories.get(id)
      if (before === undefined) return refuse('deleted', 'That text box no longer exists')
      if (font !== 'Courier') return refuse('unsupported', 'Use Courier to preserve the story encoding and advances')
      if (start >= end || end > before.text.length || before.text.slice(start, end).includes('\n'))
        return refuse('invalid', 'Choose characters within one line')
      const styles = overwrite(before.styles ?? [], { start, end, font, weight, color })
      if (styles.length > 128) return refuse('unsupported', 'Use at most 128 styled ranges in a story')
      return { id, before, after: { ...before, styles: styles.length === 0 ? undefined : styles } }
    },
    check: ({ managed: state }, change) => {
      if (state === undefined) return refuse('unsupported', 'This PDF cannot edit stories')
      const { id, before, after } = change
      if (before === null || after === null || !sameStory({ ...before, styles: after.styles }, after))
        return refuse('invalid', 'Style changes must preserve the original text and placement')
      if (!sameStory(state.stories.get(id) ?? null, before)) return refuse('changed_since', 'The text box changed')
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
      id: Schema.decodeUnknownSync(Target)('p_4g0R'),
      start: Schema.decodeUnknownSync(Amount)(1),
      end: Schema.decodeUnknownSync(Amount)(4),
      font: 'Courier',
      weight: 'bold',
      color: Schema.decodeUnknownSync(Ink)('#ff0000'),
    },
  })
