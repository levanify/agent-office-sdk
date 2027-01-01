import { taking, defineEdit, isRefusal } from '@office/core'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { changeNote } from '../../model/note-edits.ts'
import { At, found } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const setFootnote = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'setFootnote',
  says: 'Changes the text of a footnote, or removes it with its mark in the text',
  input: taking({
    footnote: At,
    text: Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(100_000))).annotate({
      description: 'null removes it',
    }),
    linksMayGo: Schema.optional(Schema.Boolean),
  }),
  resolve: (doc, input, context) => {
    const at = found(doc, input.footnote)
    return isRefusal(at) ? at : changeNote(new Making(doc, context), 'footnote', at, { ...input, at: input.footnote })
  },
  example: { footnote: 'footnote 1', text: 'Audited' },
})
