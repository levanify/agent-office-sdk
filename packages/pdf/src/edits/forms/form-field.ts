import { Schema } from 'effect'
import { defineEdit, refuse } from '@office/core'
import { Design, WidgetInput, validateDesign } from '../../model/widget-design.ts'
import type { ArrangementState } from '../../model/page-arrangement.ts'
import { pageEdit } from '../undo/restore-pages.ts'
export const formField = defineEdit<ArrangementState, ArrangementState>()({
  ...pageEdit,
  name: 'formField',
  role: 'editor',
  says: 'Add a named PDF field with visible widgets and ordered focus',
  input: WidgetInput,
  stored: Design,
  example: { kind: 'text', name: 'Name', widgets: [{ pageId: '3 0 R', left: 20, bottom: 45, right: 100, top: 65 }] },
  resolve: (state, input, context) => {
    if (state.arrangement === undefined) {
      context.leaveToServer?.()
      return refuse('invalid', 'Use a PDF source when adding fields')
    }
    const design = Schema.decodeUnknownSync(Design)({
      ...input,
      required: input.required ?? false,
      options: input.options ?? [],
      before: input.before ?? null,
    })
    return validateDesign(state.arrangement.fields(), design) ?? design
  },
})
