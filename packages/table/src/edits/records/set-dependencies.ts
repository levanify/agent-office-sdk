import { defineEdit } from '@office/core'
import { z } from 'zod'
import { checkDependencies, planEdit, planFields } from '../../model/planning.ts'
import type { Base, BaseReader } from '../../model/records.ts'
import { scheduleEdit } from '../undo/restore-plan.ts'
const edge = z.strictObject({
  kind: z.literal('finishToStart'),
  from: z.string(),
  to: z.string(),
  lag: z.int().nonnegative(),
})
export const setDependencies = defineEdit<BaseReader, Base>()({
  ...scheduleEdit,
  name: 'setDependencies',
  role: 'editor',
  check: checkDependencies,
  says: 'Replace the finish-to-start task links for two date fields. Preview successor moves before applying the proposed edits.',
  input: z.strictObject({ ...planFields, links: z.array(edge).max(1000).readonly() }),
  example: {
    table: 't_1',
    start: 'f_1',
    end: 'f_2',
    links: [{ kind: 'finishToStart', from: 'r_2', to: 'r_3', lag: 1 }],
  },
  resolve: (state, input) => planEdit(state, input, { links: input.links }),
})
