import { defineEdit } from '@office/core'
import { z } from 'zod'
import { checkCapture, planEdit, planFields } from '../../model/planning.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { scheduleEdit } from '../undo/restore-plan.ts'
export const freezeBaseline = defineEdit<BaseReader, Base>()({
  ...scheduleEdit,
  name: 'freezeBaseline',
  role: 'editor',
  check: checkCapture,
  says: 'Freeze the current task dates once for a table. Compare planned and current dates in a schedule.',
  input: z.strictObject(planFields),
  example: { table: 't_1', start: 'f_1', end: 'f_2' },
  resolve: (state, input, context) =>
    planEdit(state, input, { revision: 'b_' + context.ids.next().replace(/[^a-zA-Z0-9]/g, '') }),
})
