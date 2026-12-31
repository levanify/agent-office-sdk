import { Schema } from 'effect'
import { count, defineTable, given, sql } from './db/table.ts'

const looks = Schema.Struct({ looks: count })
export const request = defineTable('request', {
  add: { run: sql`insert into request (id, looks) values (${given('id')}, 1)` },
  addClosed: { run: sql`insert into request (id, looks, closed_at) values (${given('id')}, 1, now())` },
  next: {
    gives: looks,
    run: sql`update request set looks = looks + 1 where id = ${given('id')} and session_id = my_session() returning looks`,
  },
  again: {
    gives: looks,
    run: sql`insert into request (id, looks) values (${given('id')}, 1) on conflict (organisation_id, id) do update set looks = request.looks + 1 where request.person_id = me() returning looks`,
  },
  open: {
    gives: Schema.Struct({ open: Schema.Boolean }),
    run: sql`select closed_at is null as open from request where id = ${given('id')} and person_id = me() for share`,
  },
  close: {
    run: sql`update request set closed_at = coalesce(closed_at, now()) where id = ${given('id')} and person_id = me()`,
  },
})
