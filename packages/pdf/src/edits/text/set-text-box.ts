import { Amount, isRefusal, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import {
  SetTextBox,
  BoxUpdate,
  fits,
  sameStory,
  StoryText,
  forWriting,
  writable,
  type StoryState,
} from '../../model/text-box.ts'

export const setTextBox: Edit<StoryState, StoryState, 'setTextBox', z.infer<typeof SetTextBox>, BoxUpdate> = defineEdit<
  StoryState,
  StoryState
>()({
  name: 'setTextBox',
  role: 'editor',
  version: 1,
  input: SetTextBox,
  stored: BoxUpdate,
  says: 'Insert Courier text on a blank PDF page in points from the top left or replace its text by ID',
  refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
  resolve: (source, change, context) => {
    const state = forWriting(source, change.revision, context)
    if (isRefusal(state)) return state

    if ('id' in change) {
      const before = state.stories.get(change.id)
      if (before === undefined) return refuse('deleted', 'That text box no longer exists')
      if (before.styles !== undefined && before.text !== change.text)
        return refuse('unsupported', 'Clear range styles before replacing this story')
      return { id: change.id, before, after: { ...before, text: change.text } }
    }
    const id = state.targets[change.page - 1]
    if (id === undefined) return refuse('invalid', 'Choose a page in this PDF')
    const before = state.stories.get(id) ?? null,
      after = { box: change.box, size: change.size, text: change.text }
    if (before !== null && !sameStory(before, after))
      return refuse('changed_since', 'Use the existing box ID to replace its text')
    return { id, before, after }
  },
  check: ({ managed: state }, change) => {
    if (state === undefined) return refuse('unsupported', 'This PDF cannot edit stories')
    const { id, before, after } = change
    const space = state.slots.get(id)
    if (space === undefined || state.hasImages(id))
      return refuse('unsupported', 'Use a blank unrotated page without other resources')
    if (!sameStory(state.stories.get(id) ?? null, before)) return refuse('changed_since', 'The text box changed')
    if (after !== null && !fits(space, after))
      return refuse('invalid', 'Fit every line inside the box and the box inside the page')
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
    page: 1,
    box: { x: Amount.parse(12), y: Amount.parse(10), width: Amount.parse(30), height: Amount.parse(22) },
    size: Amount.parse(10),
    text: StoryText.parse('Alpha\nBeta'),
  },
})
