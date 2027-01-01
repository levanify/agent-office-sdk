import { Schema } from 'effect'
import { date } from '@office/core'
import { defineTable, given, sql } from './db/table.ts'

export const moveOut = defineTable('move_out', {
  one: {
    gives: Schema.Struct({ asked_by: Schema.String, goes_from: date }),
    run: sql`select asked_by, goes_from from move_out`,
  },
  ask: { run: sql`insert into move_out (code, goes_from) values (${given('code')}, ${given('from')})` },
  cancel: { run: sql`delete from move_out` },
})
