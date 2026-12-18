import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const DraftRow = z.object({ id: z.string(), made_by: z.string(), mine: z.boolean(), state: z.enum(['private', 'review', 'merged', 'closed']), why: z.string(), request_id: z.string().nullable(), allowed: z.array(z.string()) }).readonly()
export type DraftRow = z.infer<typeof DraftRow>
export const draft = defineTable('draft', {
  add: { run: sql`insert into draft (id, request_id, why) values (${given('id')}, ${given('request')}, ${given('why')})` },
  one: { gives: DraftRow, run: sql`select id, made_by, made_by = me() as mine, state, why, request_id, allowed from draft where id = ${given('id')} for update` },
  put: { run: sql`update draft set state = ${given('state')}, touched_at = now() where id = ${given('id')}` },
  allow: { run: sql`update draft set allowed = ${given('allowed')}::jsonb where id = ${given('id')}` },
  stillOpen: { gives: z.object({ id: z.string() }), run: sql`select id from draft where state in ('private', 'review') limit 1` },
  closeOld: { run: sql`update draft set state = 'closed' where state in ('private', 'review') and touched_at < now() - interval '30 days'` },
})
