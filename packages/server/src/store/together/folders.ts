import { Schema } from 'effect'
import { date } from '@office/core'
import { count, defineTogether, given, sql } from '../db/table.ts'
import { Item } from '../folder-change.ts'

const revision = Schema.Struct({ revision: count })
const listed = Schema.Struct({
  id: Schema.String,
  type: Schema.String,
  title: Schema.String,
  in: Schema.NullOr(Schema.String),
  workspace: Schema.String,
})
export const Lately = Schema.Struct({
  changed_at: Schema.NullOr(date),
  changed_by: Schema.NullOr(Schema.String),
  changed_app: Schema.NullOr(Schema.String),
  review: Schema.NullOr(Schema.String),
})
export type Lately = typeof Lately.Type
const inPages = Schema.Struct({ ...listed.fields, key: Schema.String, ...Lately.fields })
export const folders = defineTogether(
  [
    'folder',
    'artifact',
    'workspace',
    'grant',
    'folder_change',
    'person',
    'change',
    'request',
    'session',
    'draft',
    'draft_file',
  ],
  {
    hold: { run: sql`select hold(${given('workspace')})` },
    addFolder: {
      gives: revision,
      run: sql`select add_folder(${given('workspace')}, ${given('id')}, ${given('name')}, ${given('in')}, ${given('change')}, ${given('request')}) as revision`,
    },
    addFile: {
      gives: revision,
      run: sql`select add_file(${given('workspace')}, ${given('id')}, ${given('type')}, ${given('title')}, ${given('in')}, ${given('alone')}, ${given('origin')}, ${given('change')}, ${given('request')}) as revision`,
    },
    rename: {
      gives: revision,
      run: sql`select rename_item(${given('workspace')}, ${given('id')}, ${given('name')}, ${given('base')}, ${given('change')}, ${given('request')}) as revision`,
    },
    move: {
      gives: revision,
      run: sql`select move_items(${given('workspace')}, ${given('ids')}, ${given('in')}, ${given('base')}, ${given('change')}, ${given('request')}) as revision`,
    },
    removeEmpty: {
      gives: revision,
      run: sql`select remove_empty_folder(${given('workspace')}, ${given('id')}, ${given('base')}, ${given('change')}, ${given('request')}) as revision`,
    },
    bin: {
      gives: revision,
      run: sql`select bin_items(${given('workspace')}, ${given('approved')}, ${given('folder')}, ${given('change')}, ${given('request')}) as revision`,
    },
    undo: {
      gives: revision,
      run: sql`select undo_changes(${given('workspace')}, ${given('which')}, ${given('change')}, ${given('request')}) as revision`,
    },
    restore: {
      gives: revision,
      run: sql`select restore_item(${given('workspace')}, ${given('id')}, ${given('change')}, ${given('request')}) as revision`,
    },
    stamps: {
      gives: Schema.Struct({ stamps: Schema.NullOr(Schema.Array(Schema.String)) }),
      run: sql`select in_folder(${given('workspace')}, ${given('id')}) as stamps`,
    },
    stampOf: {
      gives: Schema.Struct({ stamp: Schema.String }),
      run: sql`select a.id || '@' || a.moved_in || '@' || a.revision as stamp from artifact a where (a.id in (select g.artifact_id from my_grants() g) or (not a.restricted and a.workspace_id in (select g.workspace_id from my_grants() g))) and a.id = ${given('id')} and not a.gone`,
    },
    named: {
      gives: listed,
      run: sql`select x.* from (select f.id, 'folder' as type, f.name as title, f.parent_id as "in", f.workspace_id as workspace from folder f where f.id = any (${given('ids')}) and role_in(f.workspace_id) is not null
    union all select a.id, a.type, a.title, a.folder_id, a.workspace_id from artifact a where (a.id in (select g.artifact_id from my_grants() g) or (not a.restricted and a.workspace_id in (select g.workspace_id from my_grants() g))) and a.id = any (${given('ids')})) x order by x.type = 'folder' desc, lower(x.title), x.id`,
    },
    inside: {
      gives: inPages,
      run: sql`select z.*, l.* from (select y.* from (select x.*, (case when x.type = 'folder' then '0' else '1' end || lower(x.title) || chr(1) || x.id) collate "C" as key from (select f.id, 'folder' as type, f.name as title, f.parent_id as "in", f.workspace_id as workspace from folder f where f.workspace_id = ${given('workspace')} and f.parent_id is not distinct from ${given('in')} and not f.gone and role_in(f.workspace_id) is not null
    union all select a.id, a.type, a.title, a.folder_id, a.workspace_id from artifact a where (a.id in (select g.artifact_id from my_grants() g) or (not a.restricted and a.workspace_id in (select g.workspace_id from my_grants() g))) and a.workspace_id = ${given('workspace')} and a.folder_id is not distinct from ${given('in')} and not a.gone) x) y where ${given('after')}::text is null or y.key > ${given('after')} order by y.key limit ${given('limit')}) z left join lateral lately(z.id) l on true order by z.key`,
    },
    shared: {
      gives: inPages,
      run: sql`select z.*, l.* from (select y.* from (select a.id, a.type, a.title, null as "in", a.workspace_id as workspace, (lower(a.title) || chr(1) || a.id) collate "C" as key from artifact a where a.id in (select g.artifact_id from my_grants() g) and role_in(a.workspace_id) is null and not a.gone) y where ${given('after')}::text is null or y.key > ${given('after')} order by y.key limit ${given('limit')}) z left join lateral lately(z.id) l on true order by z.key`,
    },
    binned: {
      gives: inPages,
      run: sql`select z.*, l.* from (select y.* from (select x.*, (to_char(1e16 - extract(epoch from x.gone_at) * 1000000, 'FM00000000000000000') || x.id) collate "C" as key from (select f.id, 'folder' as type, f.name as title, f.parent_id as "in", f.workspace_id as workspace, f.gone_at from folder f where f.workspace_id = ${given('workspace')} and f.gone and role_in(f.workspace_id) >= 3 and not exists (select from folder p where p.id = f.parent_id and p.gone and p.moved_in = f.moved_in)
    union all select a.id, a.type, a.title, a.folder_id, a.workspace_id, a.gone_at from artifact a where a.workspace_id = ${given('workspace')} and a.gone and (select max(g.role) from my_grants() g where g.artifact_id = a.id or (not a.restricted and g.workspace_id = a.workspace_id)) = 4 and not exists (select from folder p where p.id = a.folder_id and p.gone and p.moved_in = a.moved_in)) x) y where ${given('after')}::text is null or y.key > ${given('after')} order by y.key limit ${given('limit')}) z left join lateral lately(z.id) l on true order by z.key`,
    },
    history: {
      gives: Schema.Struct({
        id: Schema.String,
        revision: count,
        by: Schema.String,
        at: date,
        says: Schema.String,
        request: Schema.NullOr(Schema.String),
      }),
      run: sql`select c.id, c.revision, p.name as "by", c.at, c.says, c.request_id as request from folder_change c join person p on p.id = c.person_id where c.workspace_id = ${given('workspace')} and c.revision < ${given('before')} and exists (select from history_for(${given('workspace')}) h where h.revision = c.revision) order by c.revision desc limit ${given('limit')}`,
    },
    lastDid: {
      gives: Schema.Struct({ after: Schema.Array(Item) }),
      run: sql`select after from folder_change where workspace_id = ${given('workspace')} and revision = ${given('revision')}`,
    },
  },
)
