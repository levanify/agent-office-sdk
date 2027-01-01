import { Schema } from 'effect'
import { date } from '@office/core'
import { defineTable, given, sql } from './db/table.ts'

export const accessChange = defineTable('access_change', {
  add: {
    run: sql`insert into access_change (id, about, approval_id, what) values (${given('id')}, ${given('about')}, ${given('approval')}, ${given('what')}::text::jsonb)`,
  },
  about: {
    gives: Schema.Struct({ person_id: Schema.String, what: Schema.Unknown, at: date }),
    run: sql`select person_id, what, at from access_change where about = ${given('about')} order by number`,
  },
})
