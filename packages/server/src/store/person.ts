import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const Person = z.object({ id: z.string(), name: z.string(), email: z.string(), colour: z.string() }).readonly()
export type Person = z.infer<typeof Person>
export const agentFor = (app: string, person: string): string => `${app}, for ${person}`
export const person = defineTable('person', {
  administrators: { gives: z.object({ name: z.string() }), run: sql`select p.name from member m join person p on p.id = m.person_id where m.administrator and m.left_at is null order by m.joined_at, p.id limit 3` },
  some: { gives: Person, run: sql`select id, name, email, colour from person where id = any (${given('ids')})` },
})
