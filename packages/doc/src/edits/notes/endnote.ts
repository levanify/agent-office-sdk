import { defineEdit, isRefusal, refuse } from '@office/core'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { addNote, changeNote } from '../../model/note-edits.ts'
import { At, found } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const endnote = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'endnote',
  says: 'Add an endnote at a body paragraph and offset. At endnote 1 or its ID, set text or remove with null. Use setSection to number and place notes.',
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed', 'unsupported'],
  input: z.strictObject({
    at: At,
    text: z.string().min(1).max(100000).nullable(),
    offset: z.int().nonnegative().optional(),
    linksMayGo: z.boolean().optional(),
  }),
  resolve: (doc, input, context) => {
    const at = found(doc, input.at)
    if (isRefusal(at)) return at
    const making = new Making(doc, context)
    if (at.element.name === 'w:endnote') {
      if (input.offset !== undefined) return refuse('invalid', 'Choose a body paragraph when inserting at an offset')
      return changeNote(making, 'endnote', at, input)
    }
    if (at.spot.drawing !== undefined || input.linksMayGo !== undefined || input.text === null)
      return refuse('invalid', 'Choose an existing endnote to change or remove')
    return addNote(making, 'endnote', { ...input, text: input.text })
  },
  example: { at: 'paragraph 1', text: 'Figures exclude tax' },
})
