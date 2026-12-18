import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const snapshot = defineTable('snapshot', {
  before: { gives: z.object({ revision: count, path: z.string(), size: count }), run: sql`select revision, path, size from snapshot where artifact_id = ${given('artifact')} and revision <= ${given('revision')} order by revision desc limit 1` },
  add: { run: sql`insert into snapshot (artifact_id, revision, path, size) values (${given('artifact')}, ${given('revision')}, ${given('path')}, ${given('size')}) on conflict do nothing` },
  all: { gives: z.object({ path: z.string() }), run: sql`select path from snapshot where artifact_id = ${given('artifact')}` },
  thinOut: { gives: z.object({ path: z.string() }), run: sql`delete from snapshot s where s.at < now() - interval '30 days'
    and exists (select from snapshot b where b.artifact_id = s.artifact_id and b.revision < s.revision and b.revision / 1000 = s.revision / 1000) and exists (select from snapshot n where n.artifact_id = s.artifact_id and n.revision > s.revision) returning s.path` },
  forget: { run: sql`delete from snapshot where artifact_id = ${given('artifact')}` },
})
