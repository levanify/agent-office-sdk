import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'
import { DidBefore } from './rests-on.ts'

export const sent = defineTable('sent', {
  one: { gives: z.object({ print: z.string(), request_id: z.string().nullable(), did: DidBefore }), run: sql`select print, request_id, did from sent where app = ${given('app')} and change_id = ${given('changeId')}` },
  shorten: { run: sql`update sent set did = did #- '{body,notes}' where at < now() - interval '90 days' and did #> '{body,notes}' is not null` },
  add: { run: sql`insert into sent (app, change_id, request_id, print, did) values (${given('app')}, ${given('changeId')}, ${given('request')}, ${given('print')}, ${given('did')}::jsonb)` },
})
