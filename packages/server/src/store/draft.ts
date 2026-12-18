import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const DraftRow = z.object({ id: z.string(), made_by: z.string(), mine: z.boolean(), state: z.enum(['private', 'review', 'merged', 'closed']), why: z.string(), request_id: z.string().nullable(), allowed: z.array(z.string()), handed_by: z.string().nullable(), handed_at: z.date().nullable() }).readonly()
export type DraftRow = z.infer<typeof DraftRow>
export const draft = defineTable('draft', {
  add: { run: sql`insert into draft (id, request_id, why) values (${given('id')}, ${given('request')}, ${given('why')})` },
  one: { gives: DraftRow, run: sql`select id, made_by, made_by = me() as mine, state, why, request_id, allowed, handed_by, handed_at from draft where id = ${given('id')} for update` },
  put: { run: sql`update draft set state = ${given('state')}, touched_at = now(), handed_by = case when ${given('state')} = 'review' then handed_by end, handed_at = case when ${given('state')} = 'review' then handed_at end where id = ${given('id')}` },
  handOver: { run: sql`update draft set handed_by = me(), handed_at = now(), touched_at = now() where id = ${given('id')} and state = 'review'` },
  takeBack: { run: sql`update draft set handed_by = null, handed_at = null where id = ${given('id')}` },
  allow: { run: sql`update draft set allowed = ${given('allowed')}::jsonb where id = ${given('id')}` },
  closeOld: { run: sql`update draft set state = 'closed', handed_by = null, handed_at = null where state in ('private', 'review') and touched_at < now() - interval '30 days'` },
})
