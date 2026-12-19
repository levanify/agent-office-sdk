import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const session = defineTable('session', {
  mine: { gives: z.object({ id: z.string(), app: z.string(), app_name: z.string(), kind: z.string(), only_reads: z.boolean(), started_at: z.date(), ends_at: z.date(), this: z.boolean() }), run: sql`select id, app, app_name, kind, only_reads, started_at, ends_at, id = my_session() as this from session where person_id = me() and ended_at is null and ends_at > now() order by started_at desc` },
  one: { gives: z.object({ kind: z.string(), signed: z.boolean() }), run: sql`select kind, signed_with is not null as signed from session where id = ${given('id')}` },
  end: { run: sql`update session set ended_at = now() where id = ${given('id')} and person_id = me() and ended_at is null` },
  endSigned: { run: sql`update session set ended_at = now() where signed_with = ${given('key')} and ended_at is null` },
  endAll: { run: sql`update session set ended_at = now() where person_id = ${given('person')} and ended_at is null` },
})
