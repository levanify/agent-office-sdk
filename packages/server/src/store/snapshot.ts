import { Schema } from 'effect'
import { count, defineTable, given, sql } from './db/table.ts'

export const snapshot = defineTable('snapshot', {
  before: {
    gives: Schema.Struct({ revision: count, path: Schema.String, size: count }),
    run: sql`select revision, path, size from snapshot where artifact_id = ${given('artifact')} and revision <= ${given('revision')} order by revision desc limit 1`,
  },
  add: {
    run: sql`insert into snapshot (artifact_id, revision, path, size) values (${given('artifact')}, ${given('revision')}, ${given('path')}, ${given('size')}) on conflict do nothing`,
  },
  all: {
    gives: Schema.Struct({ path: Schema.String }),
    run: sql`select path from snapshot where artifact_id = ${given('artifact')}`,
  },
  thinOut: {
    gives: Schema.Struct({ path: Schema.String }),
    run: sql`delete from snapshot s where s.at < now() - interval '30 days'
    and exists (select from snapshot b where b.artifact_id = s.artifact_id and b.revision < s.revision and b.revision / 1000 = s.revision / 1000) and exists (select from snapshot n where n.artifact_id = s.artifact_id and n.revision > s.revision) returning s.path`,
  },
  forget: { run: sql`delete from snapshot where artifact_id = ${given('artifact')}` },
})
