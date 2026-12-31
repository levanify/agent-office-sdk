import { Schema } from 'effect'
import { count, defineTable, given, sql } from './db/table.ts'

export const GrantRow = Schema.Struct({
  principal: Schema.String,
  kind: Schema.Literals(['person', 'group', 'organization', 'invite']),
  name: Schema.String,
  role: count,
})
export type GrantRow = typeof GrantRow.Type
export const grant = defineTable('grant', {
  on: {
    gives: GrantRow,
    run: sql`select g.principal, p.kind, p.name, g.role from "grant" g join principal p on p.id = g.principal where coalesce(g.workspace_id, g.artifact_id) = ${given('about')} order by g.role desc, p.name, p.id`,
  },
  put: {
    run: sql`insert into "grant" (id, workspace_id, artifact_id, principal, role) values (${given('id')}, ${given('workspace')}, ${given('artifact')}, ${given('principal')}, ${given('role')})
    on conflict (organisation_id, coalesce(workspace_id, artifact_id), principal) do update set role = excluded.role, made = false`,
  },
  forMaker: {
    run: sql`insert into "grant" (id, workspace_id, principal, role, made) values (${given('id')}, ${given('workspace')}, ${given('principal')}, 4, true) on conflict do nothing`,
  },
  ownerless: {
    gives: Schema.Struct({ id: Schema.String, title: Schema.String }),
    run: sql`select a.id, a.title from artifact a where not a.gone and not exists (select from readers(a.id) r where r.role = 4) order by a.title limit 200`,
  },
  remove: {
    run: sql`delete from "grant" where coalesce(workspace_id, artifact_id) = ${given('about')} and principal = ${given('whose')}`,
  },
  called: {
    gives: Schema.Struct({ name: Schema.String }),
    run: sql`select name from principal where id = ${given('principal')}`,
  },
})
