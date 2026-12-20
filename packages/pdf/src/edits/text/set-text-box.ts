import { Amount, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import { BoxChange, BoxUpdate, fits, sameStory, StoryText, type BoxReader, type TextWriter } from '../../model/text-box.ts'

export const setTextBox: Edit<BoxReader, TextWriter, 'setTextBox', z.infer<typeof BoxChange>, BoxUpdate> = defineEdit<BoxReader, TextWriter>()({
  name: 'setTextBox', role: 'editor', version: 1, input: BoxChange, stored: BoxUpdate,
  says: 'Insert Courier text on a blank PDF page in points from the top left or replace its text by ID',
  refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
  resolve: (state, change) => {
    if ('id' in change) {
      const before = state.stories.get(change.id)
      if (before === undefined) return refuse('deleted', 'That text box no longer exists')
      if (before.styles !== undefined && before.text !== change.text) return refuse('unsupported', 'Clear range styles before replacing this story')
      return { id: change.id, before, after: { ...before, text: change.text } }
    }
    const id = state.targets[change.page - 1]
    if (id === undefined) return refuse('invalid', 'Choose a page in this PDF')
    const before = state.stories.get(id) ?? null, after = { box: change.box, size: change.size, text: change.text }
    if (before !== null && !sameStory(before, after)) return refuse('changed_since', 'Use the existing box ID to replace its text')
    return { id, before, after }
  },
  check: (state, { id, before, after }) => {
    const space = state.slots.get(id)
    if (space === undefined || state.hasImages(id)) return refuse('unsupported', 'Use a blank unrotated page without other resources')
    if (!sameStory(state.stories.get(id) ?? null, before)) return refuse('changed_since', 'The text box changed')
    if (after !== null && !fits(space, after)) return refuse('invalid', 'Fit every line inside the box and the box inside the page')
    return undefined
  },
  touches: (_state, { id }) => [{ writes: placeOf(id), what: 'content' }],
  apply: (state, { id, before, after }) => {
    state.changeBox({ id, before, after })
    return undoWith(setTextBox, { id, before: after, after: before })
  },
  example: { page: 1, box: { x: Amount.parse(12), y: Amount.parse(10), width: Amount.parse(30), height: Amount.parse(22) }, size: Amount.parse(10), text: StoryText.parse('Alpha\nBeta') },
})
