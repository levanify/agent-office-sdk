import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const snapshot = defineTable('snapshot', {
  before: { gives: z.object({ revision: count, path: z.string(), size: count }), run: sql`select revision, path, size from snapshot where artifact_id = ${given('artifact')} and revision <= ${given('revision')} order by revision desc limit 1` },
  add: { run: sql`insert into snapshot (artifact_id, revision, path, size) values (${given('artifact')}, ${given('revision')}, ${given('path')}, ${given('size')}) on conflict do nothing` },
  all: { gives: z.object({ path: z.string() }), run: sql`select path from snapshot where artifact_id = ${given('artifact')}` },
  forget: { run: sql`delete from snapshot where artifact_id = ${given('artifact')}` },
})
