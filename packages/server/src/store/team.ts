import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const team = defineTable('team', {
  all: { gives: z.object({ id: z.string(), name: z.string() }), run: sql`select id, name from team order by name, id` },
  add: { run: sql`insert into team (id, name) values (${given('id')}, ${given('name')})` },
  remove: { run: sql`delete from team where id = ${given('id')}` },
})
