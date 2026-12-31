import { Schema } from 'effect'
import { defineEdit, refuse } from '@office/core'
import { FillChange, FillInput, answerProblem } from '../../model/form-field.ts'
import { arrangementReasons, type ArrangementState } from '../../model/page-arrangement.ts'
import { pageEdit } from '../undo/restore-pages.ts'

export const fill = defineEdit<ArrangementState, ArrangementState>()({
  ...pageEdit,
  name: 'fill',
  role: 'editor',
  says: 'Fill a PDF field and update all its visible widgets',
  input: FillInput,
  stored: FillChange,
  example: { fieldId: 'f_5g0R', value: 'After' },
  refuses: [...arrangementReasons, 'not_allowed'],
  resolve: (state, { fieldId, value }, context) => {
    if (state.arrangement === undefined) {
      context.leaveToServer?.()
      return refuse('invalid', 'Fill an editable PDF on its server')
    }
    const field = state.arrangement.fields().find((f) => f.fieldId === fieldId)
    if (field === undefined) return refuse('deleted', 'Choose a current PDF field')
    return (
      answerProblem(field, value) ??
      Schema.decodeUnknownSync(FillChange)({ fieldId, before: field.value, after: value })
    )
  },
})
