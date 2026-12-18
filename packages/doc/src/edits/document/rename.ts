import { defineEdit, refuse, UserText } from '@office/core'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { asSteps } from '../undo/put-back.ts'

export const rename = defineEdit<DocReader, Doc>()({
  ...asSteps, name: 'rename', says: 'Gives the document another title',
  input: z.strictObject({ title: z.string().max(500) }),
  resolve: (doc, { title }, context) => (title.trim() === '' ? refuse('invalid', 'A title cannot be empty') : new Making(doc, context).steps([{ kind: 'title', title: UserText.parse(title.trim()) }])),
  example: { title: 'Board report' },
})
