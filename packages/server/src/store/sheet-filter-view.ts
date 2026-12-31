import { filterView } from '@office/core'
import { Schema } from 'effect'
import { defineTable, given, sql } from './db/table.ts'

const views = Schema.Array(Schema.Struct({ target: Schema.String, view: filterView })).check(Schema.isMaxLength(24))
const state = Schema.Struct({
  session: Schema.String,
  sequence: Schema.Int.check(Schema.isGreaterThan(0)),
  until: Schema.Int,
  views,
  undo: Schema.optional(views),
  redo: Schema.optional(views),
})
export type FilterState = typeof state.Type
export const sheetFilterView = defineTable('sheet_filter_view', {
  start: {
    run: sql`insert into sheet_filter_view (artifact_id,state) values (${given('id')},${given('state')}::text::jsonb) on conflict do nothing`,
  },
  lock: {
    gives: Schema.Struct({ state }),
    run: sql`select state from sheet_filter_view where artifact_id = ${given('id')} for update`,
  },
  change: {
    run: sql`update sheet_filter_view set state = ${given('state')}::text::jsonb where artifact_id = ${given('id')}`,
  },
})
