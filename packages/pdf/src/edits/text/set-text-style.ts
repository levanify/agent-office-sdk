import { Amount, defineEdit, placeOf, refuse, undoWith, type Edit } from '@office/core'
import type { z } from 'zod'
import { BoxUpdate, sameStory, type TextReader, type TextWriter } from '../../model/text-box.ts'
import { Ink, overwrite, StyleChange } from '../../model/text-style.ts'
import { Target } from '../../model/outline.ts'
import { setTextBox } from './set-text-box.ts'

export const setTextStyle: Edit<TextReader, TextWriter, 'setTextStyle', z.infer<typeof StyleChange>, BoxUpdate> = defineEdit<TextReader, TextWriter>()({
  name: 'setTextStyle', role: 'editor', version: 1, input: StyleChange, stored: BoxUpdate,
  says: 'Set Courier weight and RGB color within one PDF line at zero-based offsets, excluding the end',
  refuses: ['invalid', 'deleted', 'unsupported', 'changed_since'],
  resolve: (state, { id, start, end, font, weight, color }) => {
    const before = state.stories.get(id)
    if (before === undefined) return refuse('deleted', 'That text box no longer exists')
    if (font !== 'Courier') return refuse('unsupported', 'Use Courier to preserve the story encoding and advances')
    if (start >= end || end > before.text.length || before.text.slice(start, end).includes('\n')) return refuse('invalid', 'Choose characters within one line')
    const styles = overwrite(before.styles ?? [], { start, end, font, weight, color })
    if (styles.length > 128) return refuse('unsupported', 'Use at most 128 styled ranges in a story')
    const { text, box, size } = before
    return { id, before, after: styles.length === 0 ? { text, box, size } : { text, box, size, styles } }
  },
  check: (state, { id, before, after }) => {
    if (before === null || after === null || !sameStory({ ...before, styles: after.styles }, after)) return refuse('invalid', 'Style changes must preserve the original text and placement')
    if (!sameStory(state.stories.get(id) ?? null, before)) return refuse('changed_since', 'The text box changed')
    return undefined
  },
  touches: (_state, { id }) => [{ writes: placeOf(id), what: 'content' }],
  apply: (state, { id, before, after }) => {
    state.changeBox({ id, before, after })
    return undoWith(setTextBox, { id, before: after, after: before })
  },
  example: { id: Target.parse('p_4g0R'), start: Amount.parse(1), end: Amount.parse(4), font: 'Courier', weight: 'bold', color: Ink.parse('#ff0000') },
})
