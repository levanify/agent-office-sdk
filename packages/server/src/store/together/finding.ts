import { Schema } from 'effect'
import { count, defineTogether, given, sql } from '../db/table.ts'
import { Lately } from './folders.ts'

export const Found = Schema.Struct({
  id: Schema.String,
  type: Schema.String,
  title: Schema.String,
  place: Schema.NullOr(Schema.String),
  shown_at: Schema.NullOr(Schema.String),
  text: Schema.NullOr(Schema.String),
  score: count,
  ...Lately.fields,
})
export type Found = typeof Found.Type
export const finding = defineTogether(
  [
    'artifact',
    'search_entry',
    'search_word',
    'folder',
    'grant',
    'change',
    'request',
    'session',
    'person',
    'draft',
    'draft_file',
    'link',
  ],
  {
    stale: {
      gives: Schema.Struct({ id: Schema.String, old: count, waiting: count }),
      run: sql`with linked as materialized (select l.artifact_id, l.source_id, l.state, l.checked_to from link l where l.artifact_id = any (${given('ids')})), open as materialized (select s.id, s.revision, s.gone from artifact s where s.id in (select source_id from linked) and role_on(s.id) is not null)
    select l.artifact_id as id, count(*) filter (where l.state <> 'current' and l.checked_to >= s.revision or s.gone) as old, count(*) filter (where l.checked_to < s.revision and not s.gone) as waiting from linked l join open s on s.id = l.source_id where l.state <> 'current' or s.gone or l.checked_to < s.revision group by l.artifact_id`,
    },
    find: {
      gives: Found,
      run: sql`with recursive within as (select id from folder where id = ${given('where')} union select f.id from folder f join within w on f.parent_id = w.id),
      mine as materialized (select a.id, a.type, a.title, a.title_words, a.revision = a.searched_to as fresh, v.role from artifact a join visible() v on v.artifact_id = a.id where not a.gone
        and (${given('where')}::text is null or a.workspace_id = ${given('where')} or a.id = ${given('where')} or a.folder_id in (select id from within)) and (${given('type')}::text is null or a.type = ${given('type')})),
      files as materialized (select coalesce(array_agg(id) filter (where fresh), '{}') as ids from mine),
      said as (select w.ordinality as n, w.value ->> 'says' as says, array(select translate(x, '/_-–—&', '      ') from jsonb_array_elements_text(w.value -> 'same') x) as same, array(select x from jsonb_array_elements_text(w.value -> 'begins') x) as begins from jsonb_array_elements(${given('words')}::text::jsonb) with ordinality w),
      asked as materialized (select n, says, own, own || (select coalesce(string_agg('(' || q::text || ')', ' | '), '')::tsquery from unnest(same) x, lateral (values (phraseto_tsquery('english', x)), (phraseto_tsquery('simple', x))) y (q) where numnode(q) > 0) as words
        from said, lateral (select phraseto_tsquery('english', translate(says, '/_-–—&', '      ')) || phraseto_tsquery('simple', translate(says, '/_-–—&', '      ')) || (select coalesce(string_agg(quote_literal(x) || ':*', ' | '), '')::tsquery from unnest(begins) x) as own) z),
      named_exactly as materialized (select a.n, m.id, 0.9 as fits from asked a join mine m on m.title_words @@ a.words),
      told_exactly as materialized (select a.n, e.artifact_id as id, e.place, e.size, e.fits from asked a cross join lateral door.places_with(a.own, a.words, (select ids from files)) e join mine m on m.id = e.artifact_id and e.role <= m.role),
      unknown as materialized (select n, says, (case when says ~ '^[[:alnum:]]+$' then quote_literal(says) || ':*' else '' end)::tsquery || (select coalesce(string_agg(quote_literal(w.found), ' | '), '')::tsquery
          from door.words_like(a.says) w) as near
        from asked a where length(says) > 2 and n not in (select n from named_exactly) and n not in (select n from told_exactly)),
      named as (select * from named_exactly union all select a.n, m.id, 0.7 from unknown a join mine m on m.title_words @@ a.near),
      told as materialized (select * from told_exactly union all select a.n, e.artifact_id, e.place, e.size, 0.7 from unknown a cross join lateral door.places_with(a.near, a.near, (select ids from files)) e join mine m on m.id = e.artifact_id and e.role <= m.role),
      rare as (select n, ln(2 + (select count(*) from mine) * 10.0 / count(*)) as weight from (select n from named union all select n from told) x group by n),
      spots as (select id, place, max(size) as size from told group by id, place union all select distinct id, null, 0 from named),
      pairs as (select id, place, n, max(fits) as fits from (select id, place, n, fits from told union all select s.id, s.place, d.n, d.fits from named d join spots s on s.id = d.id) x group by id, place, n),
      best as (select p.id, p.place, sum(p.fits * r.weight) - least(max(s.size), 2000) / 10000.0 - case when p.place is null then 0.01 else 0 end as score from pairs p join rare r using (n) join spots s on s.id = p.id and coalesce(s.place, '') = coalesce(p.place, '') group by p.id, p.place
        order by score desc, p.id, p.place nulls first offset ${given('skip')} limit ${given('limit')})
    select b.id, m.type, m.title, b.place, e.shown_at, case when e.text is null then null else left(case when e.title = '' then e.text else e.title || ': ' || e.text end, 300) end as text, b.score, l.*
      from best b join mine m on m.id = b.id left join search_entry e on e.artifact_id = b.id and e.place = b.place left join lateral lately(b.id) l on true order by b.score desc, b.id, b.place nulls first`,
    },
    latest: {
      gives: Schema.Struct({
        id: Schema.String,
        type: Schema.String,
        title: Schema.String,
        workspace: Schema.String,
        ...Lately.fields,
      }),
      run: sql`with recursive within as (select id from folder where id = ${given('where')} union select f.id from folder f join within w on f.parent_id = w.id) select z.*, l.* from (select a.id, a.type, a.title, a.workspace_id as workspace, a.changed_at as at from artifact a where (a.id in (select g.artifact_id from my_grants() g) or (not a.restricted and a.workspace_id in (select g.workspace_id from my_grants() g))) and not a.gone and (${given('type')}::text is null or a.type = ${given('type')}) and (${given('where')}::text is null or a.workspace_id = ${given('where')} or a.id = ${given('where')} or a.folder_id in (select id from within)) order by a.changed_at desc, a.id offset ${given('skip')} limit ${given('limit')}) z left join lateral lately(z.id) l on true order by z.at desc, z.id`,
    },
  },
)
