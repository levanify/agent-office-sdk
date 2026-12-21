import { Amount, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import { BoundsChange, BoxUpdate, fits, sameStory, type TextReader, type TextWriter } from '../../model/text-box.ts'
import { sameStyles } from '../../model/text-style.ts'
import { Target } from '../../model/outline.ts'
import { setTextBox } from './set-text-box.ts'

export const setTextBounds: Edit<TextReader, TextWriter, 'setTextBounds', z.infer<typeof BoundsChange>, BoxUpdate> = defineEdit<TextReader, TextWriter>()({
  name: 'setTextBounds', role: 'editor', version: 1, input: BoundsChange, stored: BoxUpdate,
  says: 'Move and resize a PDF story within the visible crop, keeping explicit lines or wrapping by character',
  refuses: ['invalid', 'deleted', 'changed_since'],
  resolve: (state, { id, box, fit }) => {
    const before = state.stories.get(id)
    if (before === undefined) return refuse('deleted', 'That text box no longer exists')
    const after = { ...before, box, fit: fit === 'wrap' ? fit : undefined }
    return { id, before, after }
  },
  check: (state, { id, before, after }) => {
    const space = state.slots.get(id)
    if (space === undefined || before === null || after === null) return refuse('deleted', 'That text box no longer exists')
    if (!sameStory(state.stories.get(id) ?? null, before)) return refuse('changed_since', 'The text box changed')
    if (before.text !== after.text || before.size !== after.size || !sameStyles(before, after)) return refuse('invalid', 'Moving text must preserve its content and style')
    if (!fits(space, after)) return refuse('invalid', 'The new box would clip the text or extend outside the visible crop')
    return undefined
  },
  touches: (_state, { id }) => [{ writes: placeOf(id), what: 'content' }],
  apply: (state, { id, before, after }) => {
    state.changeBox({ id, before, after })
    return undoWith(setTextBox, { id, before: after, after: before })
  },
  example: { id: Target.parse('p_3g0R'), box: { x: Amount.parse(12), y: Amount.parse(10), width: Amount.parse(18), height: Amount.parse(46) }, fit: 'wrap' },
})
