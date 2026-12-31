import { Schema } from 'effect'
import { date } from '@office/core'
import { defineTable, given, sql } from './db/table.ts'

const Confirmed = Schema.Struct({ source: Schema.String, people: Schema.Array(Schema.String) })
export type Confirmed = typeof Confirmed.Type
export const DraftRow = Schema.Struct({
  id: Schema.String,
  made_by: Schema.String,
  mine: Schema.Boolean,
  opens: Schema.Boolean,
  state: Schema.Literals(['private', 'review', 'merged', 'closed']),
  why: Schema.String,
  request_id: Schema.NullOr(Schema.String),
  allowed: Schema.Array(Confirmed),
  handed_by: Schema.NullOr(Schema.String),
  handed_at: Schema.NullOr(date),
})
export type DraftRow = typeof DraftRow.Type
export const draft = defineTable('draft', {
  add: {
    run: sql`insert into draft (id, request_id, why) values (${given('id')}, ${given('request')}, ${given('why')})`,
  },
  one: {
    gives: DraftRow,
    run: sql`select id, made_by, made_by = me() as mine, draft_opens(made_by, state, allowed) as opens, state, why, request_id, allowed, handed_by, handed_at from draft where id = ${given('id')} for update`,
  },
  ofUpload: {
    gives: Schema.Struct({ id: Schema.String, state: Schema.Literals(['private', 'review', 'merged', 'closed']) }),
    run: sql`select d.id, d.state from draft d where d.made_by = me() and d.state <> 'closed' and exists (select from draft_file f where f.draft_id = d.id and f.artifact_id = ${given('artifact')} and f.came_as = ${given('cameAs')}) order by d.made_at desc limit 1`,
  },
  put: {
    run: sql`update draft set state = ${given('state')}, touched_at = now(), handed_by = case when ${given('state')} = 'review' then handed_by end, handed_at = case when ${given('state')} = 'review' then handed_at end where id = ${given('id')}`,
  },
  handOver: {
    run: sql`update draft set handed_by = me(), handed_at = now(), touched_at = now() where id = ${given('id')} and state = 'review'`,
  },
  takeBack: { run: sql`update draft set handed_by = null, handed_at = null where id = ${given('id')}` },
  allow: { run: sql`update draft set allowed = ${given('allowed')}::text::jsonb where id = ${given('id')}` },
  closeOld: {
    run: sql`update draft set state = 'closed', handed_by = null, handed_at = null where state in ('private', 'review') and touched_at < now() - interval '30 days'`,
  },
})
