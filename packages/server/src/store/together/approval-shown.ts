import { z } from 'zod'
import { defineTogether, given, sql } from '../db/table.ts'
import { RestsOn } from '../rests-on.ts'

const Shows = z.object({ says: z.string(), items: z.array(z.object({ name: z.string(), detail: z.string() })) })
export const ApprovalShown = z.object({ id: z.string(), state: z.enum(['waiting', 'approved', 'declined', 'expired', 'withdrawn']), shows: Shows, rests: RestsOn, asked_by: z.string(), app_name: z.string(), kind: z.string(), ends_at: z.date() }).readonly()
export const approvalShown = defineTogether(['approval', 'session', 'person'], {
  one: { gives: ApprovalShown, run: sql`select a.id, approval_now(a.state, a.ends_at, a.session_id) as state, a.shows, a.rests, p.name as asked_by, s.app_name, s.kind, a.ends_at from approval a join session s on s.id = a.session_id join person p on p.id = a.person_id where a.id = ${given('id')}` },
})
