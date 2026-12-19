import { defineTable, given, sql } from './db/table.ts'

export const sourceUse = defineTable('source_use', {
  cite: { run: sql`insert into source_use (source_id, artifact_id, branch) values (${given('source')}, ${given('artifact')}, ${given('branch')}) on conflict (organisation_id, source_id, artifact_id, branch) do update set still_cited = true` },
  noLonger: { run: sql`update source_use set still_cited = false where artifact_id = ${given('artifact')} and branch = ${given('branch')} and source_id = any (${given('sources')})` },
})
