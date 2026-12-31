import { Schema } from 'effect'
import { count, defineTable, given, sql } from './db/table.ts'

export const Item = Schema.Struct({
  kind: Schema.String,
  id: Schema.String,
  in: Schema.NullOr(Schema.String),
  name: Schema.String,
  gone: Schema.Boolean,
})
const Row = Schema.Struct({
  id: Schema.String,
  workspace_id: Schema.String,
  revision: count,
  before: Schema.Array(Item),
  after: Schema.Array(Item),
  open: Schema.Boolean,
})
export type FolderChangeRow = typeof Row.Type
export const folderChange = defineTable('folder_change', {
  find: {
    gives: Row,
    run: sql`select id, workspace_id, revision, before, after, role_in(workspace_id) is not null as open from folder_change where id = any (${given('ids')})`,
  },
  ofRequest: {
    gives: Row,
    run: sql`select id, workspace_id, revision, before, after, role_in(workspace_id) is not null as open from folder_change where request_id = ${given('request')}`,
  },
  undoing: {
    gives: Schema.Struct({ id: Schema.String, revision: count, undoes: Schema.Array(Schema.String) }),
    run: sql`select id, revision, undoes from folder_change where undoes && ${given('ids')}`,
  },
})
