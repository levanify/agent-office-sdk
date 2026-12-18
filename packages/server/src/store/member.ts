import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const member = defineTable('member', {
  active: { gives: z.object({ person_id: z.string(), administrator: z.boolean() }), run: sql`select person_id, administrator from member where left_at is null order by joined_at, person_id` },
  holdAll: { run: sql`select from member where left_at is null order by person_id for no key update` },
  leave: { run: sql`update member set left_at = now(), administrator = false where person_id = ${given('person')} and left_at is null` },
  comeBack: { run: sql`update member set left_at = null where person_id = ${given('person')} and left_at is not null` },
  setAdministrator: { run: sql`update member set administrator = ${given('on')} where person_id = ${given('person')} and left_at is null` },
})
