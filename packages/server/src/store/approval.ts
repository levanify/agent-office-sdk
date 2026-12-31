import { Schema } from 'effect'
import { date } from '@office/core'
import { defineTable, given, sql } from './db/table.ts'
import { DidBefore, RestsOn } from './sent.ts'

export const ApprovalRow = Schema.Struct({
  id: Schema.String,
  session_id: Schema.String,
  request_id: Schema.String,
  action: Schema.String,
  asked: Schema.Unknown,
  shows: Schema.Unknown,
  based_on: Schema.String,
  state: Schema.Literals(['waiting', 'approved', 'declined', 'expired', 'withdrawn']),
  did: Schema.NullOr(DidBefore),
  instead: Schema.NullOr(Schema.Struct({ refused: Schema.String, message: Schema.String })),
  rests: RestsOn,
  ends_at: date,
  asked_by: Schema.String,
  made_at: date,
})
export type ApprovalRow = typeof ApprovalRow.Type
export const approval = defineTable('approval', {
  add: {
    run: sql`insert into approval (id, request_id, action, asked, print, shows, based_on, instead, rests) values (${given('id')}, ${given('request')}, ${given('action')}, ${given('asked')}::text::jsonb, ${given('print')}, ${given('shows')}::text::jsonb, ${given('based')}, ${given('instead')}::text::jsonb, ${given('rests')}::text::jsonb)`,
  },
  one: {
    gives: ApprovalRow,
    run: sql`select id, session_id, request_id, action, asked, shows, based_on, approval_now(state, ends_at, session_id) as state, did, instead, rests, ends_at, person_id as asked_by, made_at from approval where id = ${given('id')} for update`,
  },
  same: {
    gives: Schema.Struct({ id: Schema.String, state: Schema.Literals(['waiting', 'approved']) }),
    run: sql`select id, state from approval where session_id = my_session() and action = ${given('action')} and print = ${given('print')} and based_on = ${given('based')} and ((state = 'waiting' and ends_at > now()) or (state = 'approved' and decided_at > now() - interval '24 hours')) order by made_at desc limit 1`,
  },
  decide: {
    run: sql`update approval set state = ${given('state')}, decided_by = me(), decided_at = now(), did = ${given('did')}::text::jsonb where id = ${given('id')} and state = 'waiting' and ends_at > now()`,
  },
  withdraw: {
    run: sql`update approval set state = 'withdrawn', decided_at = now() where request_id = ${given('request')} and state = 'waiting' and id is distinct from ${given('except')}`,
  },
})
