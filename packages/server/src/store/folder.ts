import { Schema } from 'effect'
import { count, countOrNull, defineTable, given, sql } from './db/table.ts'

export const Folder = Schema.Struct({
  id: Schema.String,
  workspace_id: Schema.String,
  parent_id: Schema.NullOr(Schema.String),
  name: Schema.String,
  gone: Schema.Boolean,
  moved_in: count,
  role: countOrNull,
})
export type Folder = typeof Folder.Type
export const folder = defineTable('folder', {
  one: {
    gives: Folder,
    run: sql`select id, workspace_id, parent_id, name, gone, moved_in, mine.role from (select role_in(coalesce((select workspace_id from folder where id = ${given('id')}), '')) as role offset 0) mine cross join lateral (select f.*, mine.role as of_one from folder f where f.id = ${given('id')} offset 0) its where mine.role is not null`,
  },
  within: {
    gives: Folder,
    run: sql`select id, workspace_id, parent_id, name, gone, moved_in, 1 as role from folder where workspace_id = ${given('workspace')} and parent_id is not distinct from ${given('parent')} and not gone order by lower(name), id`,
  },
  named: {
    gives: Schema.Struct({ id: Schema.String }),
    run: sql`select id from folder where workspace_id = ${given('workspace')} and parent_id is not distinct from ${given('parent')} and plain(name) = plain(${given('name')}) and not gone`,
  },
  forget: {
    run: sql`delete from folder f where f.gone and f.gone_at < now() - make_interval(days => ${given('days')}) and not exists (select from folder c where c.parent_id = f.id) and not exists (select from artifact a where a.folder_id = f.id)`,
  },
})
