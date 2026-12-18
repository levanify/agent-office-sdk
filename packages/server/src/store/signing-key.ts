import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const signingKey = defineTable('signing_key', {
  add: { run: sql`insert into signing_key (id, name, algorithm, public_key) values (${given('id')}, ${given('name')}, ${given('algorithm')}, ${given('publicKey')})` },
  live: { gives: z.object({ id: z.string(), name: z.string(), algorithm: z.string(), made_by: z.string(), made_at: z.date() }), run: sql`select id, name, algorithm, made_by, made_at from signing_key where ended_at is null order by made_at desc, id` },
  end: { run: sql`update signing_key set ended_at = now() where id = ${given('id')} and ended_at is null` },
})
