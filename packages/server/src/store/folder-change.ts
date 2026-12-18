import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const Item = z.object({ kind: z.string(), id: z.string(), in: z.string().nullable(), name: z.string(), gone: z.boolean() }).readonly()
export const folderChange = defineTable('folder_change', {
  find: { gives: z.object({ id: z.string(), workspace_id: z.string(), revision: count, request_id: z.string().nullable(), undoes: z.string().nullable(), before: z.array(Item), after: z.array(Item) }), run: sql`select id, workspace_id, revision, request_id, undoes, before, after from folder_change where id = any (${given('ids')}) and role_in(workspace_id) is not null` },
  ofRequest: { gives: z.object({ id: z.string(), workspace_id: z.string(), revision: count, before: z.array(Item), after: z.array(Item) }), run: sql`select id, workspace_id, revision, before, after from folder_change where request_id = ${given('request')} and role_in(workspace_id) is not null order by revision desc` },
  undone: { gives: z.object({ id: z.string(), undoes: z.string() }), run: sql`select id, undoes from folder_change where undoes = any (${given('ids')})` },
})
