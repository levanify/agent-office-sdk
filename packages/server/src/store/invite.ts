import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const invite = defineTable('invite', {
  add: { run: sql`insert into invite (id, key_print, email, administrator) values (${given('id')}, ${given('print')}, ${given('email')}, ${given('administrator')})` },
  all: { gives: z.object({ id: z.string(), email: z.string(), administrator: z.boolean(), ends_at: z.date(), used_by: z.string().nullable(), used_issuer: z.string().nullable(), used_at: z.date().nullable() }), run: sql`select id, email, administrator, ends_at, used_by, used_issuer, used_at from invite order by made_at desc` },
  remove: { run: sql`delete from invite where id = ${given('id')} and used_at is null` },
})
