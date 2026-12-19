import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const SourceFileRow = z.object({ id: z.string(), name: z.string(), type: z.string(), size: count, pages: z.number().nullable(), path: z.string() }).readonly()
export type SourceFileRow = z.infer<typeof SourceFileRow>
export const sourceFile = defineTable('source_file', {
  one: { gives: SourceFileRow, run: sql`select id, name, type, size, pages, path from source_file s where id = ${given('id')} and (added_by = me() or exists (select from source_use u where u.source_id = s.id and still_opens(u.artifact_id, nullif(u.branch, 'main'), case when u.still_cited then 1 else 3 end)))` },
  add: { run: sql`insert into source_file (id, name, type, size, pages, path) values (${given('id')}, ${given('name')}, ${given('type')}, ${given('size')}, ${given('pages')}, ${given('path')})` },
  forgetUnused: { gives: z.object({ path: z.string() }), run: sql`delete from source_file s where added_at < now() - interval '1 day' and not exists (select from source_use u where u.source_id = s.id) returning path` },
})
