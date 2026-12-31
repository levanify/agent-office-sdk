import { Schema } from 'effect'
import { count, defineTogether, given, sql } from '../db/table.ts'

export const watching = defineTogether(['workspace', 'folder', 'artifact', 'grant', 'access_change'], {
  spaces: {
    gives: Schema.Struct({ id: Schema.String, name: Schema.String, revision: count }),
    run: sql`select id, name, revision from workspace where role_in(id) is not null`,
  },
  around: {
    gives: Schema.Struct({ access: Schema.String, shared: Schema.String }),
    run: sql`select (select coalesce(max(number), 0) from access_change)::text || ' ' || md5((select door.principals())::text) as access, (select md5(coalesce(string_agg(a.id || ' ' || a.moved_in, ' ' order by a.id), '')) from artifact a
    where role_in(a.workspace_id) is null and a.id in (select g.artifact_id from "grant" g where not g.made and g.artifact_id is not null and g.principal = any ((select door.principals())::text[]))) as shared`,
  },
  open: {
    gives: Schema.Struct({ print: Schema.String }),
    run: sql`select (select coalesce(sum(hashtextextended(coalesce(g.artifact_id, g.workspace_id), g.role)), 0) from my_grants() g)::text || ' ' || (select coalesce(sum(hashtextextended(a.id, 0)), 0) from artifact a where a.restricted and a.workspace_id in (select g.workspace_id from my_grants() g))::text as print`,
  },
  seen: {
    gives: Schema.Struct({ seen: Schema.Boolean }),
    run: sql`select exists (select from folder where workspace_id = ${given('workspace')} and moved_in > ${given('since')}) or exists (select from artifact a where a.workspace_id = ${given('workspace')} and a.moved_in > ${given('since')} and role_on(a.id) is not null) as seen`,
  },
})
