import { Schema } from 'effect'
import { date } from '@office/core'
import { defineTogether, given, sql } from '../db/table.ts'
import { RestsOn } from '../sent.ts'

const Shows = Schema.Struct({
  says: Schema.String,
  items: Schema.Array(Schema.Struct({ name: Schema.String, detail: Schema.String })),
})
export const ApprovalShown = Schema.Struct({
  id: Schema.String,
  state: Schema.Literals(['waiting', 'approved', 'declined', 'expired', 'withdrawn']),
  shows: Shows,
  rests: RestsOn,
  asked_by: Schema.String,
  app_name: Schema.String,
  kind: Schema.String,
  ends_at: date,
})
export const approvalShown = defineTogether(['approval', 'session', 'person'], {
  one: {
    gives: ApprovalShown,
    run: sql`select a.id, approval_now(a.state, a.ends_at, a.session_id) as state, a.shows, a.rests, p.name as asked_by, s.app_name, s.kind, a.ends_at from approval a join session s on s.id = a.session_id join person p on p.id = a.person_id where a.id = ${given('id')}`,
  },
})
