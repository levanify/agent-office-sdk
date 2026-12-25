import { z } from 'zod'
import { defineTable, sql } from './db/table.ts'

export const member = defineTable('member', {
  active: {
    gives: z.object({ person_id: z.string(), administrator: z.boolean() }),
    run: sql`select person_id, administrator from member where principals <> '{}' order by joined_at, person_id`,
  },
})
