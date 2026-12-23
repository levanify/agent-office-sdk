import { defineEdit, isRefusal } from '@office/core'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { changeNote } from '../../model/note-edits.ts'
import { At, found } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const setFootnote = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setFootnote',
  says: 'Changes the text of a footnote, or removes it with its mark in the text',
  input: z.strictObject({
    footnote: At,
    text: z.string().min(1).max(100_000).nullable().describe('null removes it'),
    linksMayGo: z.boolean().optional(),
  }),
  resolve: (doc, input, context) => {
    const at = found(doc, input.footnote)
    return isRefusal(at) ? at : changeNote(new Making(doc, context), 'footnote', at, { ...input, at: input.footnote })
  },
  example: { footnote: 'footnote 1', text: 'Audited' },
})
