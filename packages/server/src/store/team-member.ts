import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const teamMember = defineTable('team_member', {
  all: { gives: z.object({ team_id: z.string(), person_id: z.string() }), run: sql`select team_id, person_id from team_member` },
  add: { run: sql`insert into team_member (team_id, person_id) values (${given('team')}, ${given('person')}) on conflict do nothing` },
  remove: { run: sql`delete from team_member where team_id = ${given('team')} and person_id = ${given('person')}` },
  removeFromAll: { run: sql`delete from team_member where person_id = ${given('person')}` },
})
