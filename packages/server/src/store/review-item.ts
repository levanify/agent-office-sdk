import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const ReviewItem = z.object({ id: z.string(), artifact_id: z.string(), place: z.string(), shown_at: z.string(), why: z.string(), main: z.unknown(), proposed: z.unknown(), based_on: z.string(), choice: z.string().nullable() }).readonly()
export type ReviewItem = z.infer<typeof ReviewItem>
export const reviewItem = defineTable('review_item', {
  of: { gives: ReviewItem, run: sql`select id, artifact_id, place, shown_at, why, main, proposed, based_on, choice from review_item where draft_id = ${given('draft')} order by artifact_id, place` },
  put: { run: sql`insert into review_item (id, draft_id, artifact_id, place, shown_at, why, main, proposed, based_on) values (${given('id')}, ${given('draft')}, ${given('artifact')}, ${given('place')}, ${given('shown')}, ${given('why')}, ${given('main')}::jsonb, ${given('proposed')}::jsonb, ${given('based')})
    on conflict (organisation_id, draft_id, artifact_id, place) do update set shown_at = excluded.shown_at, why = excluded.why, main = excluded.main, proposed = excluded.proposed, based_on = excluded.based_on,
    choice = case when review_item.based_on = excluded.based_on then review_item.choice end, decided_by = case when review_item.based_on = excluded.based_on then review_item.decided_by end` },
  choose: { run: sql`update review_item set choice = ${given('choice')}, decided_by = me(), decided_at = now() where id = ${given('id')} and draft_id = ${given('draft')}` },
  remove: { run: sql`delete from review_item where draft_id = ${given('draft')} and not (id = any (${given('keep')}))` },
  forget: { run: sql`delete from review_item where artifact_id = ${given('artifact')}` },
})
