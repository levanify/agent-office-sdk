import { Schema } from 'effect'
import { date } from '@office/core'
import { defineTogether, given, sql } from '../db/table.ts'

export const Why = Schema.Literals(['asked', 'ended', 'copying', 'moved', 'arriving', 'deleting'])
const Held = Schema.Struct({
  name: Schema.String,
  closed_at: Schema.NullOr(date),
  closed_for: Schema.NullOr(Why),
  plan: Schema.NullOr(Schema.String),
  waits: Schema.NullOr(Schema.Boolean),
  ends_at: Schema.NullOr(date),
  first_letter_at: Schema.NullOr(date),
  last_letter_at: Schema.NullOr(date),
})
export type Held = typeof Held.Type
const PlanAndUse = Schema.Struct({
  plan: Schema.NullOr(Schema.String),
  most_files: Schema.NullOr(Schema.Finite),
  most_agent_work: Schema.NullOr(Schema.Finite),
  ends_at: Schema.NullOr(date),
  files: Schema.Finite,
  agent_work: Schema.Finite,
})
const ClosedOne = Schema.Struct({
  id: Schema.String,
  name: Schema.String,
  closed_for: Why,
  closed_at: date,
  closed_by: Schema.NullOr(Schema.String),
})
export type ClosedOne = typeof ClosedOne.Type
export const ending = defineTogether(['organisation', 'plan'], {
  hold: { gives: Held, run: sql`select * from door.hold_organisation()` },
  planAndUse: { gives: PlanAndUse, run: sql`select * from door.plan_and_use()` },
  administrators: {
    gives: Schema.Struct({ id: Schema.String }),
    run: sql`select person_id as id from member where administrator order by joined_at, person_id`,
  },
  askToLook: { run: sql`select door.ask_to_look(${given('organisation')})` },
  endPlan: { run: sql`select door.end_plan(${given('at')})` },
  noteLetter: { run: sql`select door.note_letter(${given('which')}, ${given('at')})` },
  close: { run: sql`select door.close_organisation(${given('why')}, ${given('at')})` },
  reopen: { run: sql`select door.reopen(${given('organisation')}, ${given('at')})` },
  askToDelete: { run: sql`select door.ask_to_delete(${given('at')})` },
  closed: { gives: ClosedOne, run: sql`select * from door.closed(${given('organisation')})` },
  bringBack: { run: sql`select door.bring_back(${given('organisation')}, ${given('at')})` },
  closeAgain: { run: sql`select door.close_again(${given('organisation')}, ${given('why')}, ${given('at')})` },
  beginDeleting: { run: sql`select door.begin_deleting(${given('at')})` },
  deleteRows: { run: sql`select door.delete_organisation()` },
})
