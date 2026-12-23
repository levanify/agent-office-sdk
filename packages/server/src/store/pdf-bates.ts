import { defineTable, given, sql } from './db/table.ts'
export const pdfBates = defineTable('pdf_bates', {
  release: { run: sql`delete from pdf_bates where artifact_id = ${given('artifact')} ` },
  reserve: {
    run: sql`insert into pdf_bates (artifact_id,label) select ${given('artifact')}, item from unnest(${given('labels')}::text[]) as item order by item on conflict do nothing`,
  },
})
