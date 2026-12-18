import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const GrantRow = z.object({ id: z.string(), workspace_id: z.string().nullable(), artifact_id: z.string().nullable(), person_id: z.string().nullable(), team_id: z.string().nullable(), everyone: z.boolean(), role: count, made: z.boolean() }).readonly()
export type GrantRow = z.infer<typeof GrantRow>
export const grant = defineTable('grant', {
  on: { gives: GrantRow, run: sql`select id, workspace_id, artifact_id, person_id, team_id, everyone, role, made from "grant" where coalesce(workspace_id, artifact_id) = ${given('about')} order by role desc, id` },
  put: { run: sql`insert into "grant" (id, workspace_id, artifact_id, person_id, team_id, everyone, role) values (${given('id')}, ${given('workspace')}, ${given('artifact')}, ${given('person')}, ${given('team')}, ${given('everyone')}, ${given('role')})
    on conflict (organisation_id, coalesce(workspace_id, artifact_id), coalesce(person_id, team_id, 'everyone')) do update set role = excluded.role, made = false` },
  removeFrom: { run: sql`delete from "grant" g where g.person_id = ${given('person')} and not exists (select from workspace w where w.id = g.workspace_id and w.personal_to = g.person_id)` },
  ownerless: { gives: z.object({ id: z.string(), title: z.string() }), run: sql`select a.id, a.title from artifact a where not a.gone and not exists (select from readers(a.id) r where r.role = 4) order by a.title limit 200` },
  remove: { run: sql`delete from "grant" where coalesce(workspace_id, artifact_id) = ${given('about')} and coalesce(person_id, team_id, 'everyone') = ${given('whose')}` },
})
