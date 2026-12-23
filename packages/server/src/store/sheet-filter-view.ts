import { filterView } from '@office/core'
import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

const views = z.array(z.object({ target: z.string(), view: filterView })).max(24)
const state = z.object({
  session: z.string(),
  sequence: z.int().positive(),
  until: z.int(),
  views,
  undo: views.optional(),
  redo: views.optional(),
})
export type FilterState = z.infer<typeof state>
export const sheetFilterView = defineTable('sheet_filter_view', {
  start: {
    run: sql`insert into sheet_filter_view (artifact_id,state) values (${given('id')},${given('state')}::text::jsonb) on conflict do nothing`,
  },
  lock: {
    gives: z.object({ state }),
    run: sql`select state from sheet_filter_view where artifact_id = ${given('id')} for update`,
  },
  change: {
    run: sql`update sheet_filter_view set state = ${given('state')}::text::jsonb where artifact_id = ${given('id')}`,
  },
})
