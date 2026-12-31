import { Schema } from 'effect'
import { date } from '@office/core'
import { count, defineTable, given, sql } from './db/table.ts'

export const ExportRow = Schema.Struct({
  id: Schema.String,
  artifact_id: Schema.String,
  draft_id: Schema.NullOr(Schema.String),
  revision: count,
  role: count,
  copy: Schema.String,
  name: Schema.String,
  type: Schema.String,
  path: Schema.String,
  usable: Schema.Boolean,
})
const made = defineTable('export', {
  add: {
    gives: Schema.Struct({ ends_at: date }),
    run: sql`insert into export (id, artifact_id, draft_id, revision, format, copy, role, name, type, path, size, key_print, pdf_sources) select ${given('id')}, ${given('artifact')}, ${given('draft')}, ${given('revision')}, ${given('format')}, ${given('copy')}, ${given('role')}, ${given('name')}, ${given('type')}, ${given('path')}, ${given('size')}, ${given('print')}, ${given('sources')}::text::jsonb where current_pdf_sources(${given('sources')}::text::jsonb) returning ends_at`,
  },
  byKey: {
    gives: ExportRow,
    run: sql`select id, artifact_id, draft_id, revision, role, copy, name, type, path, ends_at > now() and not exists (select from artifact a where a.id = artifact_id and a.gone) as usable from export where id = ${given('id')} and key_print = ${given('print')}`,
  },
  renew: {
    gives: Schema.Struct({ ends_at: date }),
    run: sql`update export set key_print = ${given('print')}, session_id = my_session(), used_at = null, ends_at = now() + interval '10 minutes' where id = ${given('id')} returning ends_at`,
  },
  end: { run: sql`update export set ends_at = now() where id = ${given('id')}` },
  forget: {
    gives: Schema.Struct({ path: Schema.String }),
    run: sql`delete from export where ends_at < now() - interval '1 hour' returning path`,
  },
  used: {
    run: sql`update export set used_at = now() where id = ${given('id')} and used_at is null and ends_at > now() and current_pdf_sources(pdf_sources)`,
  },
})
export { made as export_ }
