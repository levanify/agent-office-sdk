import { Schema } from 'effect'
import { giving } from '@office/core'
import { defineTable, given, sql } from './db/table.ts'

const Suggestion = Schema.Struct({ choice: Schema.String, why: Schema.optional(Schema.String), by: Schema.String })
export type Suggestion = typeof Suggestion.Type
const ByAgent = Schema.Struct({ app: Schema.String, why: Schema.String, handedBy: Schema.String })
export type ByAgent = typeof ByAgent.Type
export const Decided = Schema.Struct({
  place: Schema.String,
  choice: Schema.String,
  choices: Schema.Array(Schema.String),
  person: Schema.String,
  agent: Schema.optional(ByAgent),
})
export type Decided = typeof Decided.Type
export const cannotTell = 'cannot_tell'
const Shown = giving({ choices: Schema.Array(Schema.String) })
export const Held = Schema.Struct({ number: Schema.Finite, shown_at: Schema.String, why: Schema.String, shown: Shown })
export type Held = typeof Held.Type
export const ReviewItem = Schema.Struct({
  id: Schema.String,
  artifact_id: Schema.String,
  place: Schema.String,
  shown_at: Schema.String,
  why: Schema.String,
  shown: Shown,
  based_on: Schema.String,
  holds: Schema.Finite,
  choice: Schema.NullOr(Schema.String),
  suggestion: Schema.NullOr(Suggestion),
  decided_by: Schema.NullOr(Schema.String),
  by_agent: Schema.NullOr(ByAgent),
})
export type ReviewItem = typeof ReviewItem.Type
export const reviewItem = defineTable('review_item', {
  of: {
    gives: ReviewItem,
    run: sql`select id, artifact_id, place, shown_at, why, shown - 'rest' as shown, coalesce(jsonb_array_length(shown -> 'rest'), 0) as holds, based_on, choice, suggestion, decided_by, by_agent from review_item where draft_id = ${given('draft')} order by artifact_id, place`,
  },
  rest: {
    gives: Held,
    run: sql`select one.number::int as number, one.its ->> 'shownAt' as shown_at, one.its ->> 'why' as why, one.its -> 'sides' as shown from review_item i cross join lateral jsonb_array_elements(i.shown -> 'rest') with ordinality one (its, number) where i.id = ${given('id')} and i.draft_id = ${given('draft')} and i.artifact_id = ${given('artifact')} and one.number > ${given('after')} order by one.number limit ${given('most')}`,
  },
  put: {
    run: sql`insert into review_item (id, draft_id, artifact_id, place, shown_at, why, shown, based_on) values (${given('id')}, ${given('draft')}, ${given('artifact')}, ${given('place')}, ${given('shownAt')}, ${given('why')}, ${given('shown')}::text::jsonb, ${given('based')})
    on conflict (organisation_id, id) do update set shown_at = excluded.shown_at, shown = excluded.shown`,
  },
  choose: {
    run: sql`update review_item set choice = ${given('choice')}, decided_by = me(), decided_at = now(), by_agent = null where id = ${given('id')} and draft_id = ${given('draft')}`,
  },
  letAgent: {
    run: sql`update review_item set choice = ${given('choice')}, decided_by = me(), decided_at = now(), by_agent = ${given('agent')}::text::jsonb where id = ${given('id')} and draft_id = ${given('draft')} and choice is null`,
  },
  agree: {
    run: sql`insert into review_item (id, draft_id, artifact_id, place, shown_at, why, shown, based_on, choice, decided_by, decided_at) values (${given('id')}, ${given('draft')}, ${given('artifact')}, 'agreed', 'This file', 'Somebody who may edit this file agreed to what the draft does in it', '{"choices": ["draft"]}', ${given('based')}, 'draft', me(), now())
    on conflict (organisation_id, draft_id, artifact_id, place) do update set based_on = excluded.based_on, choice = excluded.choice, decided_by = me(), decided_at = now(), by_agent = null`,
  },
  askAgain: {
    run: sql`update review_item set suggestion = null where draft_id = ${given('draft')} and suggestion ->> 'choice' = ${given('choice')}`,
  },
  suggest: {
    run: sql`update review_item set suggestion = ${given('suggestion')}::text::jsonb where id = ${given('id')} and draft_id = ${given('draft')} and choice is null`,
  },
  remove: {
    run: sql`delete from review_item where draft_id = ${given('draft')} and artifact_id = any (${given('files')}) and not (id = any (${given('keep')}))`,
  },
  forget: { run: sql`delete from review_item where artifact_id = ${given('artifact')}` },
})
