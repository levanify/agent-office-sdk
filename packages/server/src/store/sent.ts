import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const sent = defineTable('sent', {
  one: { gives: z.object({ print: z.string(), did: z.record(z.string(), z.unknown()) }), run: sql`select print, did from sent where app = ${given('app')} and change_id = ${given('changeId')}` },
  forget: { run: sql`delete from sent where at < now() - interval '90 days'` },
  add: { run: sql`insert into sent (app, change_id, print, did) values (${given('app')}, ${given('changeId')}, ${given('print')}, ${given('did')}::jsonb)` },
})
