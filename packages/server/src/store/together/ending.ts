import { z } from 'zod'
import { defineTogether, given, sql } from '../db/table.ts'

const Why = z.enum(['asked', 'ended', 'copying', 'moved', 'arriving', 'deleting'])
const Held = z.object({
  name: z.string(), closed_at: z.date().nullable(), closed_for: Why.nullable(), plan: z.string().nullable(), waits: z.boolean().nullable(), ends_at: z.date().nullable(), first_letter_at: z.date().nullable(), last_letter_at: z.date().nullable(),
}).readonly()
export type Held = z.infer<typeof Held>
const ClosedOne = z.object({ id: z.string(), name: z.string(), closed_for: Why, closed_at: z.date(), administrator: z.boolean() }).readonly()
export type ClosedOne = z.infer<typeof ClosedOne>
export const ending = defineTogether(['organisation', 'plan'], {
  hold: { gives: Held, run: sql`select * from door.hold_organisation()` },
  administrators: { gives: z.object({ email: z.string() }), run: sql`select p.email from member m join person p on p.id = m.person_id where m.administrator and m.left_at is null and p.email <> '' order by p.email` },
  askToLook: { run: sql`select door.ask_to_look(${given('organisation')})` },
  endPlan: { run: sql`select door.end_plan(${given('at')})` },
  noteLetter: { run: sql`select door.note_letter(${given('which')}, ${given('at')})` },
  close: { run: sql`select door.close_organisation(${given('why')}, ${given('at')})` },
  reopen: { run: sql`select door.reopen(${given('organisation')}, ${given('at')})` },
  askToDelete: { run: sql`select door.ask_to_delete(${given('at')})` },
  closedOf: { gives: ClosedOne, run: sql`select * from door.closed_of(${given('arrival')})` },
  bringBack: { run: sql`select door.bring_back(${given('arrival')}, ${given('organisation')}, ${given('at')})` },
  closeAgain: { run: sql`select door.close_again(${given('organisation')}, ${given('why')}, ${given('at')})` },
  beginDeleting: { run: sql`select door.begin_deleting(${given('at')})` },
  deleteRows: { run: sql`select door.delete_organisation()` },
})
