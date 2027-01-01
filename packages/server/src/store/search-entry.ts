import { Schema } from 'effect'
import { count, defineTable, given, sql } from './db/table.ts'

export const searchEntry = defineTable('search_entry', {
  prints: {
    gives: Schema.Struct({ place: Schema.String, print: Schema.String }),
    run: sql`select place, print from search_entry where artifact_id = ${given('artifact')}`,
  },
  count: {
    gives: Schema.Struct({ n: count }),
    run: sql`select count(*)::int as n from (select from search_entry where artifact_id = ${given('artifact')} limit ${given('most')}) x`,
  },
  put: {
    run: sql`insert into search_entry (artifact_id, place, shown_at, title, text, role, print) select ${given('artifact')}, * from unnest(${given('places')}::text[], ${given('shown')}::text[], ${given('titles')}::text[], ${given('texts')}::text[], ${given('roles')}::int[], ${given('prints')}::text[])
    on conflict (organisation_id, artifact_id, place) do update set shown_at = excluded.shown_at, title = excluded.title, text = excluded.text, role = excluded.role, print = excluded.print`,
  },
  remove: {
    run: sql`delete from search_entry where artifact_id = ${given('artifact')} and place = any (${given('places')})`,
  },
})
