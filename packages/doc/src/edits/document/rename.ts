import { taking, defineEdit, refuse, UserText } from '@office/core'
import { Schema } from 'effect'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { asSteps } from '../undo/put-back.ts'

export const rename = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'rename',
  says: 'Gives the document another title',
  input: taking({ title: Schema.String.check(Schema.isMaxLength(500)) }),
  resolve: (doc, { title }, context) =>
    title.trim() === ''
      ? refuse('invalid', 'A title cannot be empty')
      : new Making(doc, context).steps([{ kind: 'title', title: Schema.decodeUnknownSync(UserText)(title.trim()) }]),
  example: { title: 'Board report' },
})
