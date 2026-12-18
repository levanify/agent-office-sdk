import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const Item = z.object({ kind: z.string(), id: z.string(), in: z.string().nullable(), name: z.string(), gone: z.boolean() }).readonly()
const Row = z.object({ id: z.string(), workspace_id: z.string(), revision: count, before: z.array(Item), after: z.array(Item), open: z.boolean() }).readonly()
export type FolderChangeRow = z.infer<typeof Row>
export const folderChange = defineTable('folder_change', {
  find: { gives: Row, run: sql`select id, workspace_id, revision, before, after, role_in(workspace_id) is not null as open from folder_change where id = any (${given('ids')})` },
  ofRequest: { gives: Row, run: sql`select id, workspace_id, revision, before, after, role_in(workspace_id) is not null as open from folder_change where request_id = ${given('request')}` },
  undoing: { gives: z.object({ id: z.string(), revision: count, undoes: z.array(z.string()) }), run: sql`select id, revision, undoes from folder_change where undoes && ${given('ids')}` },
})
