import { Schema } from 'effect'
import { count, defineTable, given, sql } from './db/table.ts'

export const LinkRow = Schema.Struct({
  artifact_id: Schema.String,
  link_id: Schema.String,
  source_id: Schema.String,
  address: Schema.String,
  source_place: Schema.String,
  source_revision: count,
  mark: Schema.String,
  state: Schema.Literals(['current', 'changed', 'gone']),
  checked_to: count,
})
export type LinkRow = typeof LinkRow.Type
export const link = defineTable('link', {
  into: {
    gives: LinkRow,
    run: sql`select artifact_id, link_id, source_id, address, source_place, source_revision, mark, state, checked_to from link where artifact_id = ${given('artifact')} order by link_id`,
  },
  from: {
    gives: LinkRow,
    run: sql`select artifact_id, link_id, source_id, address, source_place, source_revision, mark, state, checked_to from link where source_id = ${given('source')} order by artifact_id, link_id`,
  },
  put: {
    run: sql`insert into link (artifact_id, link_id, source_id, address, source_place, source_revision, mark, state, checked_to) values (${given('artifact')}, ${given('id')}, ${given('source')}, ${given('address')}, ${given('sourcePlace')}, ${given('revision')}, ${given('mark')}, 'current', ${given('revision')})
    on conflict (organisation_id, artifact_id, link_id) do update set source_id = excluded.source_id, address = excluded.address, source_place = excluded.source_place, source_revision = excluded.source_revision, mark = excluded.mark, state = 'current', checked_to = excluded.checked_to`,
  },
  remove: { run: sql`delete from link where artifact_id = ${given('artifact')} and link_id = any (${given('ids')})` },
  checked: {
    run: sql`update link set state = ${given('state')}, address = ${given('address')}, checked_to = ${given('revision')} where artifact_id = ${given('artifact')} and link_id = ${given('id')} and source_id = ${given('source')} and checked_to <= ${given('revision')} and mark = ${given('mark')}`,
  },
  whenMade: {
    gives: Schema.Struct({ revision: count, gone: Schema.Boolean }),
    run: sql`select coalesce((select max(c.revision) from change c where c.artifact_id = ${given('source')} and c.branch = 'main' and c.at <= made.at), 0) as revision,
    exists (select from artifact a where a.id = ${given('source')} and a.gone and a.gone_at <= made.at) as gone from change made where made.artifact_id = ${given('artifact')} and made.branch = 'main' and made.revision = ${given('revision')}`,
  },
})
