import { Schema } from 'effect'
import { count, defineTogether, given, sql } from '../db/table.ts'

export const Reader = Schema.Struct({ id: Schema.String, name: Schema.String, role: count })
export type Reader = typeof Reader.Type
export const sharing = defineTogether(
  ['artifact', 'grant', 'principal', 'member', 'person', 'link', 'change', 'workspace', 'folder_change'],
  {
    readers: {
      gives: Reader,
      run: sql`select p.id, p.name, r.role from readers(${given('artifact')}) r join person p on p.id = r.person_id order by r.role desc, p.name, p.id`,
    },
    workspaceReaders: {
      gives: Reader,
      run: sql`select p.id, p.name, max(g.role) as role from "grant" g join member m on m.principals @> array[g.principal] join person p on p.id = m.person_id where g.workspace_id = ${given('workspace')} group by p.id order by 3 desc, p.name, p.id`,
    },
    people: {
      gives: Schema.Struct({
        id: Schema.String,
        name: Schema.String,
        colour: Schema.String,
        administrator: Schema.Boolean,
      }),
      run: sql`select p.id, p.name, p.colour, m.administrator from member m join person p on p.id = m.person_id where m.principals <> '{}' order by p.name, p.id`,
    },
    inWorkspace: {
      gives: Schema.Struct({ id: Schema.String, title: Schema.String }),
      run: sql`select a.id, a.title from artifact a where a.workspace_id = ${given('workspace')} and not a.restricted and not a.gone and (a.first_from is not null or exists (select from link l where l.artifact_id = a.id and exists (select from readers(a.id) r where not exists (select from readers(l.source_id) s where s.person_id = r.person_id)))) order by a.id`,
    },
    cameBack: {
      gives: Schema.Struct({ id: Schema.String, title: Schema.String }),
      run: sql`select a.id, a.title from folder_change back cross join lateral jsonb_array_elements(back.before) was join artifact a on a.id = was->>'id' and a.workspace_id = back.workspace_id
    where back.workspace_id = ${given('workspace')} and back.id = ${given('change')} and (was->>'gone')::boolean and not a.gone and (a.first_from is not null or exists (select from link l where l.artifact_id = a.id)) order by a.id`,
    },
    showsOthers: {
      gives: Schema.Struct({ shows: Schema.Boolean }),
      run: sql`select exists (select from artifact a where (a.id = ${given('about')} or (a.workspace_id = ${given('about')} and not a.restricted)) and not a.gone and (a.first_from is not null or exists (select from link l where l.artifact_id = a.id))) as shows`,
    },
    dropMade: {
      run: sql`delete from "grant" g using artifact a where a.id = g.artifact_id and a.workspace_id = ${given('workspace')} and not a.restricted and g.made and g.principal = ${given('principal')}`,
    },
    cannotRead: {
      gives: Schema.Struct({ id: Schema.String, name: Schema.String }),
      run: sql`select p.id, p.name from readers(${given('artifact')}) r join person p on p.id = r.person_id where r.role >= ${given('role')} and not exists (select from readers(${given('source')}) s where s.person_id = r.person_id and s.role >= ${given('role')}) order by p.name`,
    },
    groupsThatCannotRead: {
      gives: Schema.Struct({ name: Schema.String }),
      run: sql`with on_file as (select f.id as file, g.principal from artifact f join "grant" g on g.artifact_id = f.id or (g.workspace_id = f.workspace_id and not f.restricted) where f.id in (${given('artifact')}, ${given('source')}))
    select distinct p.name from on_file g join principal p on p.id = g.principal where g.file = ${given('artifact')} and p.kind in ('group', 'organization') and not exists (select from on_file s where s.file = ${given('source')} and s.principal = g.principal) order by 1`,
    },
    unreadableSources: {
      gives: Schema.Struct({
        artifact_id: Schema.String,
        link_id: Schema.String,
        source_id: Schema.String,
        person_id: Schema.String,
        name: Schema.String,
      }),
      run: sql`select l.artifact_id, l.link_id, l.source_id, r.person_id, p.name from link l cross join lateral readers(l.artifact_id) r join person p on p.id = r.person_id where l.artifact_id = ${given('artifact')} and not exists (select from readers(l.source_id) s where s.person_id = r.person_id) order by l.link_id, p.name`,
    },
  },
)
