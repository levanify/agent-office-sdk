import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const ApprovalRow = z.object({
  id: z.string(), session_id: z.string(), request_id: z.string(), action: z.string(), asked: z.unknown(), shows: z.unknown(), based_on: z.string(), state: z.enum(['waiting', 'approved', 'declined', 'expired', 'withdrawn']), did: z.record(z.string(), z.unknown()).nullable(), instead: z.object({ refused: z.string(), message: z.string() }).nullable(), ends_at: z.date(), asked_by: z.string(), made_at: z.date(),
}).readonly()
export type ApprovalRow = z.infer<typeof ApprovalRow>
export const approval = defineTable('approval', {
  add: { run: sql`insert into approval (id, request_id, action, asked, print, shows, based_on, instead) values (${given('id')}, ${given('request')}, ${given('action')}, ${given('asked')}::jsonb, ${given('print')}, ${given('shows')}::jsonb, ${given('based')}, ${given('instead')}::jsonb)` },
  one: { gives: ApprovalRow, run: sql`select id, session_id, request_id, action, asked, shows, based_on, case when state = 'waiting' and ends_at < now() then 'expired' else state end as state, did, instead, ends_at, person_id as asked_by, made_at from approval where id = ${given('id')} for update` },
  waiting: { gives: ApprovalRow, run: sql`select id, session_id, request_id, action, asked, shows, based_on, state, did, instead, ends_at, person_id as asked_by, made_at from approval where state = 'waiting' and ends_at > now() order by made_at desc limit 100` },
  decide: { run: sql`update approval set state = ${given('state')}, decided_by = me(), decided_at = now(), did = ${given('did')}::jsonb where id = ${given('id')} and state = 'waiting' and ends_at > now()` },
  withdraw: { run: sql`update approval set state = 'withdrawn', decided_at = now() where request_id = ${given('request')} and state = 'waiting' and id is distinct from ${given('except')}` },
})
