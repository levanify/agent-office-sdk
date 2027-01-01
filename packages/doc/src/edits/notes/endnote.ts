import { taking, defineEdit, isRefusal, refuse } from '@office/core'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { addNote, changeNote } from '../../model/note-edits.ts'
import { At, found } from '../../model/targets.ts'
import { asSteps } from '../undo/put-back.ts'

export const endnote = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'endnote',
  says: 'Add an endnote at a body paragraph. At endnote 1, set text or null to remove. setSection numbers notes.',
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed', 'unsupported'],
  input: taking({
    at: At,
    text: Schema.NullOr(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(100000))),
    offset: Schema.optional(Schema.Natural),
    linksMayGo: Schema.optional(Schema.Boolean),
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
