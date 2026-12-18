import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const Person = z.object({ id: z.string(), name: z.string(), email: z.string(), colour: z.string() }).readonly()
export type Person = z.infer<typeof Person>
export const person = defineTable('person', {
  some: { gives: Person, run: sql`select id, name, email, colour from person where id = any (${given('ids')})` },
})
