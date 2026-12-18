import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const Use = z.object({ organisation: z.string(), app: z.string(), action: z.string(), door: z.enum(['http', 'mcp']), version: z.string(), last_on: z.string() }).readonly()
export type Use = z.infer<typeof Use>
export const appVersion = defineTable('app_version', {
  keep: { run: sql`insert into app_version (app, version) values (${given('app')}, ${given('version')}) on conflict do nothing` },
  one: { gives: z.object({ version: z.string() }), run: sql`select version from app_version where app = ${given('app')}` },
})
export const actionUse = defineTable('action_use', {
  note: { run: sql`insert into action_use (app, action, door, version) values (${given('app')}, ${given('action')}, ${given('door')}, ${given('version')}) on conflict (organisation_id, app, action, door, version) do update set last_on = current_date` },
})
