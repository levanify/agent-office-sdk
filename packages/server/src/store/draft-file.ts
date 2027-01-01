import { turnedInto, placeFrom } from '@office/core'
import { Schema } from 'effect'
import { count, defineTable, given, sql } from './db/table.ts'

const Ask = Schema.Struct({ place: turnedInto(Schema.String, placeFrom), shownAt: Schema.String, why: Schema.String })
export type Ask = typeof Ask.Type
export const DraftFile = Schema.Struct({
  draft_id: Schema.String,
  artifact_id: Schema.String,
  began_at: count,
  revision: count,
  asks: Schema.Array(Ask),
})
export type DraftFile = typeof DraftFile.Type
export const draftFile = defineTable('draft_file', {
  add: {
    run: sql`insert into draft_file (draft_id, artifact_id, began_at) values (${given('draft')}, ${given('artifact')}, ${given('began')})`,
  },
  of: {
    gives: DraftFile,
    run: sql`select draft_id, artifact_id, began_at, revision, asks from draft_file where draft_id = ${given('draft')} order by artifact_id`,
  },
  one: {
    gives: DraftFile,
    run: sql`select draft_id, artifact_id, began_at, revision, asks from draft_file where draft_id = ${given('draft')} and artifact_id = ${given('artifact')}`,
  },
  cameBack: {
    run: sql`insert into draft_file (draft_id, artifact_id, began_at, asks, came_as) values (${given('draft')}, ${given('artifact')}, ${given('began')}, ${given('asks')}::text::jsonb, ${given('cameAs')})`,
  },
  saved: {
    run: sql`update draft_file set revision = ${given('revision')} where draft_id = ${given('draft')} and artifact_id = ${given('artifact')} and revision = ${given('before')}`,
  },
  forget: { run: sql`delete from draft_file where artifact_id = ${given('artifact')}` },
})
