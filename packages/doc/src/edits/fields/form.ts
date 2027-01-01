import { taking, defineEdit } from '@office/core'
import { Schema } from 'effect'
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
  input: Schema.Union([
    taking({
      lockMode: Schema.Literal('forms'),
      fields: Schema.Array(taking({ at: At, binding: Binding })).check(Schema.isMinLength(1), Schema.isMaxLength(100)),
    }),
    taking({ lockMode: Schema.Literal('none') }),
  ]),
  refuses: ['invalid', 'deleted', 'changed_since', 'not_allowed', 'unsupported'],
  resolve: (doc, args, context) =>
    setForm(new Making(doc, context), args.lockMode === 'forms' ? args.fields : undefined),
  example: { lockMode: 'forms', fields: [{ at: 'paragraph 1', binding: 'review' }] },
})
