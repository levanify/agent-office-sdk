import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const LinkRow = z.object({ artifact_id: z.string(), link_id: z.string(), source_id: z.string(), address: z.string(), source_place: z.string(), source_revision: count, mark: z.string(), state: z.enum(['current', 'changed', 'gone']), checked_to: count }).readonly()
export type LinkRow = z.infer<typeof LinkRow>
export const link = defineTable('link', {
  into: { gives: LinkRow, run: sql`select artifact_id, link_id, source_id, address, source_place, source_revision, mark, state, checked_to from link where artifact_id = ${given('artifact')} order by link_id` },
  from: { gives: LinkRow, run: sql`select artifact_id, link_id, source_id, address, source_place, source_revision, mark, state, checked_to from link where source_id = ${given('source')} order by artifact_id, link_id` },
  put: { run: sql`insert into link (artifact_id, link_id, source_id, address, source_place, source_revision, mark, state, checked_to) values (${given('artifact')}, ${given('id')}, ${given('source')}, ${given('address')}, ${given('sourcePlace')}, ${given('revision')}, ${given('mark')}, 'current', ${given('revision')})
    on conflict (organisation_id, artifact_id, link_id) do update set source_id = excluded.source_id, address = excluded.address, source_place = excluded.source_place, source_revision = excluded.source_revision, mark = excluded.mark, state = 'current', checked_to = excluded.checked_to` },
  remove: { run: sql`delete from link where artifact_id = ${given('artifact')} and link_id = any (${given('ids')})` },
  checked: { run: sql`update link set state = ${given('state')}, address = ${given('address')}, checked_to = ${given('revision')} where artifact_id = ${given('artifact')} and link_id = ${given('id')} and source_id = ${given('source')} and checked_to <= ${given('revision')} and mark = ${given('mark')}` },
})
