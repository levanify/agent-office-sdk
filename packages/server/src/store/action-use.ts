import { defineTable, given, sql } from './db/table.ts'

export const actionUse = defineTable('action_use', {
  note: { run: sql`insert into action_use (app, action, door, version) values (${given('app')}, ${given('action')}, ${given('door')}, ${given('version')}) on conflict (organisation_id, app, action, door, version) do update set last_on = current_date` },
})
