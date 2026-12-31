import { Schema } from 'effect'
import { defineTable, sql } from './db/table.ts'

export const member = defineTable('member', {
  active: {
    gives: Schema.Struct({ person_id: Schema.String, administrator: Schema.Boolean }),
    run: sql`select person_id, administrator from member where principals <> '{}' order by joined_at, person_id`,
  },
})
