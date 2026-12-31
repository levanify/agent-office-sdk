import { taking, defineEdit } from '@office/core'
import { Schema } from 'effect'
import { Words } from '../../model/content-input.ts'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { addNote } from '../../model/note-edits.ts'
import { At, Behind } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const addFootnote = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'addFootnote',
  says: 'Puts a footnote behind words of a paragraph. The footnotes number themselves',
  input: taking({
    at: At,
    behind: Schema.optional(Behind),
    offset: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0)).annotate({ description: 'Or letters counted from 0' }),
    ),
    text: Words,
  }),
  resolve: (doc, input, context) => addNote(new Making(doc, context), 'footnote', input),
  example: { at: 'paragraph 1', behind: { find: 'Revenue', which: 1 }, text: 'Unaudited, at constant exchange rates' },
})
