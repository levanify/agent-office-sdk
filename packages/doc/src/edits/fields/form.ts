import { defineEdit } from '@office/core'
import { z } from 'zod'
import type { Doc, DocReader } from '../../model/doc.ts'
import { Making } from '../../model/making.ts'
import { At } from '../../model/targets.ts'
import { Binding, setForm } from '../../model/word-forms.ts'
import { asSteps } from '../undo/put-back.ts'

export const form = defineEdit<DocReader, Doc>()({
  ...asSteps,
  name: 'form',
  role: 'owner',
  says: 'Protect a Word form with bound choices, or stop protection. Only a document owner acting in person can manage the form.',
  input: z.union([
    z.strictObject({
      lockMode: z.literal('forms'),
      fields: z
        .array(z.strictObject({ at: At, binding: Binding }))
        .min(1)
        .max(100),
    }),
    z.strictObject({ lockMode: z.literal('none') }),
  ]),
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed', 'unsupported'],
  resolve: (doc, args, context) =>
    setForm(new Making(doc, context), args.lockMode === 'forms' ? args.fields : undefined),
  example: { lockMode: 'forms', fields: [{ at: 'paragraph 1', binding: 'review' }] },
})
