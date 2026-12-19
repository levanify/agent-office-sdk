import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

const Suggestion = z.object({ choice: z.string(), why: z.string().optional(), by: z.string() }).readonly()
export type Suggestion = z.infer<typeof Suggestion>
const ByAgent = z.object({ app: z.string(), why: z.string(), handedBy: z.string() }).readonly()
export type ByAgent = z.infer<typeof ByAgent>
export const Decided = z.object({ place: z.string(), choice: z.string(), choices: z.array(z.string()), person: z.string(), agent: ByAgent.optional() }).readonly()
export type Decided = z.infer<typeof Decided>
export const cannotTell = 'cannot_tell'
export const ReviewItem = z.object({ id: z.string(), artifact_id: z.string(), place: z.string(), shown_at: z.string(), why: z.string(), shown: z.looseObject({ choices: z.array(z.string()) }), based_on: z.string(), choice: z.string().nullable(), suggestion: Suggestion.nullable(), decided_by: z.string().nullable(), by_agent: ByAgent.nullable() }).readonly()
export type ReviewItem = z.infer<typeof ReviewItem>
export const reviewItem = defineTable('review_item', {
  of: { gives: ReviewItem, run: sql`select id, artifact_id, place, shown_at, why, shown, based_on, choice, suggestion, decided_by, by_agent from review_item where draft_id = ${given('draft')} order by artifact_id, place` },
  put: { run: sql`insert into review_item (id, draft_id, artifact_id, place, shown_at, why, shown, based_on) values (${given('id')}, ${given('draft')}, ${given('artifact')}, ${given('place')}, ${given('shownAt')}, ${given('why')}, ${given('shown')}::jsonb, ${given('based')})
    on conflict (organisation_id, id) do update set shown_at = excluded.shown_at, shown = excluded.shown` },
  choose: { run: sql`update review_item set choice = ${given('choice')}, decided_by = me(), decided_at = now(), by_agent = null where id = ${given('id')} and draft_id = ${given('draft')}` },
  letAgent: { run: sql`update review_item set choice = ${given('choice')}, decided_by = me(), decided_at = now(), by_agent = ${given('agent')}::jsonb where id = ${given('id')} and draft_id = ${given('draft')} and choice is null` },
  agree: { run: sql`insert into review_item (id, draft_id, artifact_id, place, shown_at, why, shown, based_on, choice, decided_by, decided_at) values (${given('id')}, ${given('draft')}, ${given('artifact')}, 'agreed', 'This file', 'Somebody who may edit this file agreed to what the draft does in it', '{"choices": ["draft"]}', ${given('based')}, 'draft', me(), now())
    on conflict (organisation_id, draft_id, artifact_id, place) do update set based_on = excluded.based_on, choice = excluded.choice, decided_by = me(), decided_at = now(), by_agent = null` },
  askAgain: { run: sql`update review_item set suggestion = null where draft_id = ${given('draft')} and suggestion ->> 'choice' = ${given('choice')}` },
  suggest: { run: sql`update review_item set suggestion = ${given('suggestion')}::jsonb where id = ${given('id')} and draft_id = ${given('draft')} and choice is null` },
  remove: { run: sql`delete from review_item where draft_id = ${given('draft')} and artifact_id = any (${given('files')}) and not (id = any (${given('keep')}))` },
  forget: { run: sql`delete from review_item where artifact_id = ${given('artifact')}` },
})
