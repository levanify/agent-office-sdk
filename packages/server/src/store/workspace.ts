import { Schema } from 'effect'
import { count, countOrNull, defineTable, given, sql } from './db/table.ts'

export const Workspace = Schema.Struct({
  id: Schema.String,
  name: Schema.String,
  personal: Schema.Boolean,
  mine: Schema.Boolean,
  revision: count,
  zone: Schema.String,
  role: countOrNull,
})
export type Workspace = typeof Workspace.Type
export const workspace = defineTable('workspace', {
  one: {
    gives: Workspace,
    run: sql`select id, name, personal_to is not null as personal, coalesce(personal_to = me(), false) as mine, revision, zone, mine.role from (select role_in(${given('id')}) as role offset 0) mine cross join lateral (select w.*, mine.role as of_one from workspace w where w.id = ${given('id')} offset 0) its`,
  },
  hold: { run: sql`select from workspace where id = any (${given('ids')}) order by id for no key update` },
  all: {
    gives: Workspace,
    run: sql`select id, name, personal_to is not null as personal, coalesce(personal_to = me(), false) as mine, revision, zone, role_in(id) as role from workspace where role_in(id) is not null order by personal_to is null, name, id`,
  },
  mine: { gives: Schema.Struct({ id: Schema.String }), run: sql`select id from workspace where personal_to = me()` },
  add: {
    run: sql`insert into workspace (id, name, personal_to, zone) values (${given('id')}, ${given('name')}, case when ${given('personal')} then me() end, ${given('zone')}) on conflict do nothing`,
  },
  rename: { run: sql`update workspace set name = ${given('name')}, revision = revision + 1 where id = ${given('id')}` },
})
