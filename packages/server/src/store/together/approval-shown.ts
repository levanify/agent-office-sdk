import { z } from 'zod'
import { defineTogether, given, sql } from '../db/table.ts'

const Shows = z.object({ says: z.string(), items: z.array(z.object({ name: z.string(), detail: z.string() })) })
export const ApprovalShown = z.object({ id: z.string(), state: z.enum(['waiting', 'approved', 'declined', 'expired', 'withdrawn']), shows: Shows, asked_by: z.string(), app_name: z.string(), kind: z.string(), ends_at: z.date() }).readonly()
export const approvalShown = defineTogether(['approval', 'session', 'person'], {
  one: { gives: ApprovalShown, run: sql`select a.id, case when a.state = 'waiting' and a.ends_at < now() then 'expired' else a.state end as state, a.shows, p.name as asked_by, s.app_name, s.kind, a.ends_at from approval a join session s on s.id = a.session_id join person p on p.id = a.person_id where a.id = ${given('id')}` },
})
