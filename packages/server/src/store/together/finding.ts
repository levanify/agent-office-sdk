import { z } from 'zod'
import { count, defineTogether, given, sql } from '../db/table.ts'

export const Found = z.object({ id: z.string(), type: z.string(), title: z.string(), place: z.string().nullable(), shown_at: z.string().nullable(), text: z.string().nullable(), score: count }).readonly()
export type Found = z.infer<typeof Found>
export const finding = defineTogether(['artifact', 'search_entry', 'folder', 'grant', 'team_member'], {
  find: { gives: Found, run: sql`with recursive within as (select id from folder where id = ${given('where')} union select f.id from folder f join within w on f.parent_id = w.id),
      mine as materialized (select a.id, a.type, a.title, a.revision, a.searched_to, v.role from artifact a join visible() v on v.artifact_id = a.id where not a.gone
        and (${given('where')}::text is null or a.workspace_id = ${given('where')} or a.id = ${given('where')} or a.folder_id in (select id from within)) and (${given('type')}::text is null or a.type = ${given('type')})),
      asked as (select websearch_to_tsquery('english', ${given('query')}) || websearch_to_tsquery('simple', ${given('query')}) as words, ${given('query')}::text as letters),
      hits as (
        select m.id, m.type, m.title, e.place, e.shown_at, e.title as heading, e.text, ts_rank(e.words, q.words) * 2 + word_similarity(q.letters, e.title) + word_similarity(q.letters, left(e.text, 2000)) * 0.5 + word_similarity(q.letters, m.title) * 0.3 as score
          from search_entry e join mine m on m.id = e.artifact_id cross join asked q where m.searched_to = m.revision and e.role <= m.role and (e.words @@ q.words or q.letters <% (e.title || ' ' || e.text))
        union all select m.id, m.type, m.title, null, null, null, null, 1.2 + word_similarity(q.letters, m.title) from mine m cross join asked q where position(lower(q.letters) in lower(m.title)) > 0 or q.letters <% m.title)
    select id, type, title, place, shown_at, case when text is null then null else left(case when heading = '' then text else heading || ': ' || text end, 300) end as text, score from hits order by score desc, id, place nulls first offset ${given('skip')} limit ${given('limit')}` },
  latest: { gives: z.object({ id: z.string(), type: z.string(), title: z.string(), workspace: z.string() }), run: sql`with recursive within as (select id from folder where id = ${given('where')} union select f.id from folder f join within w on f.parent_id = w.id) select a.id, a.type, a.title, a.workspace_id as workspace from artifact a where (a.id in (select g.artifact_id from my_grants() g) or (not a.restricted and a.workspace_id in (select g.workspace_id from my_grants() g))) and not a.gone and (${given('type')}::text is null or a.type = ${given('type')}) and (${given('where')}::text is null or a.workspace_id = ${given('where')} or a.id = ${given('where')} or a.folder_id in (select id from within)) order by a.changed_at desc, a.id offset ${given('skip')} limit ${given('limit')}` },
})
