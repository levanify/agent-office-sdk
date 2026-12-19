import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

const Confirmed = z.object({ source: z.string(), people: z.array(z.string()).readonly() }).readonly()
export type Confirmed = z.infer<typeof Confirmed>
export const DraftRow = z.object({ id: z.string(), made_by: z.string(), mine: z.boolean(), state: z.enum(['private', 'review', 'merged', 'closed']), why: z.string(), request_id: z.string().nullable(), allowed: z.array(Confirmed).readonly(), handed_by: z.string().nullable(), handed_at: z.date().nullable() }).readonly()
export type DraftRow = z.infer<typeof DraftRow>
export const draft = defineTable('draft', {
  add: { run: sql`insert into draft (id, request_id, why) values (${given('id')}, ${given('request')}, ${given('why')})` },
  one: { gives: DraftRow, run: sql`select id, made_by, made_by = me() as mine, case when made_by <> me() and exists (select from jsonb_array_elements(allowed) a where role_on(a ->> 'source') is null and not jsonb_exists(a -> 'people', me())) then 'private' else state end as state, why, request_id, allowed, handed_by, handed_at from draft where id = ${given('id')} for update` },
  ofUpload: { gives: z.object({ id: z.string(), state: z.enum(['private', 'review', 'merged', 'closed']) }), run: sql`select d.id, d.state from draft d where d.made_by = me() and d.state <> 'closed' and exists (select from draft_file f where f.draft_id = d.id and f.artifact_id = ${given('artifact')} and f.came_as = ${given('cameAs')}) order by d.made_at desc limit 1` },
  put: { run: sql`update draft set state = ${given('state')}, touched_at = now(), handed_by = case when ${given('state')} = 'review' then handed_by end, handed_at = case when ${given('state')} = 'review' then handed_at end where id = ${given('id')}` },
  handOver: { run: sql`update draft set handed_by = me(), handed_at = now(), touched_at = now() where id = ${given('id')} and state = 'review'` },
  takeBack: { run: sql`update draft set handed_by = null, handed_at = null where id = ${given('id')}` },
  allow: { run: sql`update draft set allowed = ${given('allowed')}::jsonb where id = ${given('id')}` },
  closeOld: { run: sql`update draft set state = 'closed', handed_by = null, handed_at = null where state in ('private', 'review') and touched_at < now() - interval '30 days'` },
})
