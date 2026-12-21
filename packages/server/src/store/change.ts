import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'
import { Decided } from './review-item.ts'

export const ChangeRow = z.object({
  id: z.string(), revision: count, change_id: z.string(), person_id: z.string(), via: z.enum(['web', 'host_view', 'agent', 'merge', 'system']), connection: z.string(), request_id: z.string(), undoes: z.array(z.string()), says: z.string(), at: z.date(), moved: count,
  recorded: z.instanceof(Uint8Array), relied: z.unknown(),
}).readonly()
export type ChangeRow = z.infer<typeof ChangeRow>

export const change = defineTable('change', {
  add: { run: sql`insert into change (artifact_id, branch, revision, id, change_id, person_id, via, session_id, connection, request_id, undoes, says, at, moved, recorded, relied, decided, edited, went)
    values (${given('artifact')}, ${given('branch')}, ${given('revision')}, ${given('id')}, ${given('changeId')}, coalesce(${given('person')}, me()), ${given('via')}, my_session(), ${given('connection')}, ${given('request')}, ${given('undoes')}, ${given('says')}, ${given('at')}, ${given('moved')}, ${given('recorded')}, ${given('relied')}::text::jsonb, ${given('decided')}::text::jsonb, ${given('edited')}, ${given('went')})` },
  between: { gives: ChangeRow, run: sql`select id, revision, change_id, person_id, via, connection, request_id, undoes, says, at, moved, recorded, relied from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and revision > ${given('after')} and revision <= ${given('to')} order by revision` },
  recorded: { gives: z.object({ recorded: z.instanceof(Uint8Array) }), run: sql`select recorded from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and revision > ${given('after')} and revision <= ${given('to')} order by revision` },
  went: { gives: z.object({ id: z.string(), revision: count, undoes: z.array(z.string()), went: z.instanceof(Uint8Array) }), run: sql`select id, revision, undoes, went from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and revision > ${given('after')} and revision <= ${given('to')} and went is not null order by revision` },
  list: { gives: z.object({ id: z.string(), revision: count, person_id: z.string(), at: z.date(), says: z.string(), via: z.string(), request_id: z.string(), decided: z.array(Decided).nullable(), edited: z.boolean() }), run: sql`select id, revision, person_id, at, says, via, request_id, decided, edited from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and revision < ${given('before')} and revision > ${given('since')} order by revision desc limit ${given('limit')}` },
  reliedIn: { gives: z.object({ id: z.string(), relied: z.unknown() }), run: sql`select id, relied from change where artifact_id = ${given('artifact')} and branch = ${given('branch')} and relied is not null order by revision` },
  find: { gives: z.object({ id: z.string(), artifact_id: z.string(), branch: z.string(), revision: count, request_id: z.string(), undoes: z.array(z.string()) }), run: sql`select id, artifact_id, branch, revision, request_id, undoes from change where id = any (${given('ids')})` },
  ofRequest: { gives: z.object({ id: z.string(), artifact_id: z.string(), revision: count }), run: sql`select id, artifact_id, revision from change where request_id = ${given('request')} and branch = 'main' and via <> 'system' order by artifact_id, revision` },
  undoing: { gives: z.object({ id: z.string(), revision: count, undoes: z.array(z.string()) }), run: sql`select id, revision, undoes from change where undoes && ${given('ids')} and branch = 'main'` },
  forget: { run: sql`delete from change where artifact_id = ${given('artifact')}` },
})
