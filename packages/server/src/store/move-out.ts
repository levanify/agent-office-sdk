import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const moveOut = defineTable('move_out', {
  one: { gives: z.object({ asked_by: z.string(), goes_from: z.date() }), run: sql`select asked_by, goes_from from move_out` },
  ask: { run: sql`insert into move_out (code, goes_from) values (${given('code')}, ${given('from')})` },
  cancel: { run: sql`delete from move_out` },
})
