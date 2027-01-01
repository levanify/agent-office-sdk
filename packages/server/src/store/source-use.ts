import { Schema } from 'effect'
import { defineTable, given, sql } from './db/table.ts'

export const sourceUse = defineTable('source_use', {
  cite: {
    run: sql`insert into source_use (source_id, artifact_id, branch) values (${given('source')}, ${given('artifact')}, ${given('branch')}) on conflict (organisation_id, source_id, artifact_id, branch) do update set still_cited = true`,
  },
  readIn: {
    gives: Schema.Struct({ artifact: Schema.String }),
    run: sql`select artifact_id as artifact from source_use where source_id = ${given('source')} and branch = 'main' and still_cited and still_opens(artifact_id, null, 1) order by artifact_id`,
  },
  noLonger: {
    run: sql`update source_use set still_cited = false where artifact_id = ${given('artifact')} and branch = ${given('branch')} and source_id = any (${given('sources')})`,
  },
})
