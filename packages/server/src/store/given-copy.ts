import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const GivenCopy = z.object({ id: z.string(), artifact_id: z.string(), revision: count, copy: z.enum(['full', 'clean', 'numbers', 'refresh']), path: z.string() }).readonly()
export type GivenCopy = z.infer<typeof GivenCopy>
export const givenCopy = defineTable('given_copy', {
  one: { gives: GivenCopy, run: sql`select id, artifact_id, revision, copy, path from given_copy where id = ${given('id')}` },
  same: { gives: GivenCopy, run: sql`select id, artifact_id, revision, copy, path from given_copy where artifact_id = ${given('artifact')} and revision = ${given('revision')} and copy = ${given('copy')} and contents = ${given('contents')}` },
  ofRevision: { gives: GivenCopy, run: sql`select distinct on (copy) id, artifact_id, revision, copy, path from given_copy where artifact_id = ${given('artifact')} and revision = ${given('revision')} order by copy, made_at desc` },
  add: { run: sql`insert into given_copy (id, artifact_id, revision, copy, contents, path) values (${given('id')}, ${given('artifact')}, ${given('revision')}, ${given('copy')}, ${given('contents')}, ${given('path')}) on conflict (organisation_id, artifact_id, revision, copy, contents) do nothing` },
})
