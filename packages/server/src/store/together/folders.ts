import { z } from 'zod'
import { count, defineTogether, given, sql } from '../db/table.ts'
import { Item } from '../folder-change.ts'

const revision = z.object({ revision: count })
const listed = z.object({ id: z.string(), type: z.string(), title: z.string(), in: z.string().nullable(), workspace: z.string() })
export const folders = defineTogether(['folder', 'artifact', 'workspace', 'grant', 'team_member', 'folder_change', 'person'], {
  addFolder: { gives: revision, run: sql`select add_folder(${given('workspace')}, ${given('id')}, ${given('name')}, ${given('in')}, ${given('change')}, ${given('request')}) as revision` },
  addFile: { gives: revision, run: sql`select add_file(${given('workspace')}, ${given('id')}, ${given('type')}, ${given('title')}, ${given('in')}, ${given('alone')}, ${given('origin')}, ${given('change')}, ${given('request')}) as revision` },
  rename: { gives: revision, run: sql`select rename_item(${given('workspace')}, ${given('id')}, ${given('name')}, ${given('base')}, ${given('change')}, ${given('request')}) as revision` },
  move: { gives: revision, run: sql`select move_items(${given('workspace')}, ${given('ids')}, ${given('in')}, ${given('base')}, ${given('change')}, ${given('request')}) as revision` },
  removeEmpty: { gives: revision, run: sql`select remove_empty_folder(${given('workspace')}, ${given('id')}, ${given('base')}, ${given('change')}, ${given('request')}) as revision` },
  bin: { gives: revision, run: sql`select bin_items(${given('workspace')}, ${given('approved')}, ${given('folder')}, ${given('change')}, ${given('request')}) as revision` },
  undo: { gives: revision, run: sql`select undo_change(${given('workspace')}, ${given('which')}, ${given('change')}, ${given('request')}) as revision` },
  restore: { gives: revision, run: sql`select restore_item(${given('workspace')}, ${given('id')}, ${given('change')}, ${given('request')}) as revision` },
  stamps: { gives: z.object({ stamps: z.array(z.string()).nullable() }), run: sql`select in_folder(${given('workspace')}, ${given('id')}) as stamps` },
  stampOf: { gives: z.object({ stamp: z.string() }), run: sql`select a.id || '@' || a.moved_in || '@' || a.revision as stamp from artifact a join visible() v on v.artifact_id = a.id where a.id = ${given('id')} and not a.gone` },
  named: { gives: listed, run: sql`select x.* from (select f.id, 'folder' as type, f.name as title, f.parent_id as "in", f.workspace_id as workspace from folder f where f.id = any (${given('ids')}) and role_in(f.workspace_id) is not null
    union all select a.id, a.type, a.title, a.folder_id, a.workspace_id from artifact a join visible() v on v.artifact_id = a.id where a.id = any (${given('ids')})) x order by x.type = 'folder' desc, lower(x.title), x.id` },
  inside: { gives: listed, run: sql`select x.* from (select f.id, 'folder' as type, f.name as title, f.parent_id as "in", f.workspace_id as workspace from folder f where f.workspace_id = ${given('workspace')} and f.parent_id is not distinct from ${given('in')} and not f.gone and role_in(f.workspace_id) is not null
    union all select a.id, a.type, a.title, a.folder_id, a.workspace_id from artifact a join visible() v on v.artifact_id = a.id where a.workspace_id = ${given('workspace')} and a.folder_id is not distinct from ${given('in')} and not a.gone) x
    where (${given('after')}::text is null or (case when x.type = 'folder' then '0' else '1' end || lower(x.title) || chr(1) || x.id) collate "C" > ${given('after')}) order by (case when x.type = 'folder' then '0' else '1' end || lower(x.title) || chr(1) || x.id) collate "C" limit ${given('limit')}` },
  shared: { gives: listed, run: sql`select a.id, a.type, a.title, null as "in", a.workspace_id as workspace from artifact a join visible() v on v.artifact_id = a.id where role_in(a.workspace_id) is null and not a.gone order by lower(a.title), a.id limit ${given('limit')}` },
  binned: { gives: listed, run: sql`select x.* from (select f.id, 'folder' as type, f.name as title, f.parent_id as "in", f.workspace_id as workspace, f.gone_at from folder f where f.workspace_id = ${given('workspace')} and f.gone and role_in(f.workspace_id) >= 3 and not exists (select from folder p where p.id = f.parent_id and p.gone and p.moved_in = f.moved_in)
    union all select a.id, a.type, a.title, a.folder_id, a.workspace_id, a.gone_at from artifact a join visible() v on v.artifact_id = a.id where a.workspace_id = ${given('workspace')} and a.gone and v.role = 4 and not exists (select from folder p where p.id = a.folder_id and p.gone and p.moved_in = a.moved_in)) x order by x.gone_at desc, x.id limit ${given('limit')}` },
  history: { gives: z.object({ id: z.string(), revision: count, by: z.string(), at: z.date(), says: z.string(), request: z.string().nullable() }), run: sql`select c.id, c.revision, p.name as "by", c.at, c.says, c.request_id as request from folder_change c join person p on p.id = c.person_id where c.workspace_id = ${given('workspace')} and c.revision < ${given('before')} and exists (select from history_for(${given('workspace')}) h where h.revision = c.revision) order by c.revision desc limit ${given('limit')}` },
  lastDid: { gives: z.object({ after: z.array(Item) }), run: sql`select after from folder_change where workspace_id = ${given('workspace')} and revision = ${given('revision')}` },
})
