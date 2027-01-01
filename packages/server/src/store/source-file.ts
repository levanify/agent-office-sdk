import { Schema } from 'effect'
import { count, defineTable, given, sql } from './db/table.ts'

export const SourceFileRow = Schema.Struct({
  id: Schema.String,
  name: Schema.String,
  type: Schema.String,
  size: count,
  pages: Schema.NullOr(Schema.Finite),
  path: Schema.String,
  wherever: Schema.Boolean,
})
export type SourceFileRow = typeof SourceFileRow.Type
export const sourceFile = defineTable('source_file', {
  one: {
    gives: SourceFileRow,
    run: sql`select id, name, type, size, pages, path, added_by = me() or exists (select from source_use u where u.source_id = s.id and still_opens(u.artifact_id, nullif(u.branch, 'main'), 3)) as wherever from source_file s where id = ${given('id')}`,
  },
  add: {
    run: sql`insert into source_file (id, name, type, size, pages, path) values (${given('id')}, ${given('name')}, ${given('type')}, ${given('size')}, ${given('pages')}, ${given('path')})`,
  },
  forgetUnused: {
    gives: Schema.Struct({ path: Schema.String }),
    run: sql`delete from source_file s where added_at < now() - interval '1 day' and not exists (select from source_use u where u.source_id = s.id) returning path`,
  },
})
