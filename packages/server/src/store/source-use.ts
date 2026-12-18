import { defineTable, given, sql } from './db/table.ts'

export const sourceUse = defineTable('source_use', {
  add: { run: sql`insert into source_use (source_id, artifact_id) values (${given('source')}, ${given('artifact')}) on conflict do nothing` },
})
