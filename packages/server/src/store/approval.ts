import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'
import { DidBefore, RestsOn } from './sent.ts'

export const ApprovalRow = z.object({
  id: z.string(), session_id: z.string(), request_id: z.string(), action: z.string(), asked: z.unknown(), shows: z.unknown(), based_on: z.string(), state: z.enum(['waiting', 'approved', 'declined', 'expired', 'withdrawn']), did: DidBefore.nullable(), instead: z.object({ refused: z.string(), message: z.string() }).nullable(), rests: RestsOn, ends_at: z.date(), asked_by: z.string(), made_at: z.date(),
}).readonly()
export type ApprovalRow = z.infer<typeof ApprovalRow>
export const approval = defineTable('approval', {
  add: { run: sql`insert into approval (id, request_id, action, asked, print, shows, based_on, instead, rests) values (${given('id')}, ${given('request')}, ${given('action')}, ${given('asked')}::text::jsonb, ${given('print')}, ${given('shows')}::text::jsonb, ${given('based')}, ${given('instead')}::text::jsonb, ${given('rests')}::text::jsonb)` },
  one: { gives: ApprovalRow, run: sql`select id, session_id, request_id, action, asked, shows, based_on, approval_now(state, ends_at, session_id) as state, did, instead, rests, ends_at, person_id as asked_by, made_at from approval where id = ${given('id')} for update` },
  same: { gives: z.object({ id: z.string(), state: z.enum(['waiting', 'approved']) }), run: sql`select id, state from approval where session_id = my_session() and action = ${given('action')} and print = ${given('print')} and based_on = ${given('based')} and ((state = 'waiting' and ends_at > now()) or (state = 'approved' and decided_at > now() - interval '24 hours')) order by made_at desc limit 1` },
  decide: { run: sql`update approval set state = ${given('state')}, decided_by = me(), decided_at = now(), did = ${given('did')}::text::jsonb where id = ${given('id')} and state = 'waiting' and ends_at > now()` },
  withdraw: { run: sql`update approval set state = 'withdrawn', decided_at = now() where request_id = ${given('request')} and state = 'waiting' and id is distinct from ${given('except')}` },
})
