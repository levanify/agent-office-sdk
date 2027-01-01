import { Schema } from 'effect'
import { defineTable, given, sql } from './db/table.ts'

export const Person = Schema.Struct({ id: Schema.String, name: Schema.String, colour: Schema.String })
export type Person = typeof Person.Type
export const agentFor = (app: string, person: string): string => `${app}, for ${person}`
export const person = defineTable('person', {
  administrators: {
    gives: Schema.Struct({ name: Schema.String }),
    run: sql`select p.name from member m join person p on p.id = m.person_id where m.administrator and m.principals <> '{}' order by m.joined_at, p.id limit 3`,
  },
  some: { gives: Person, run: sql`select id, name, colour from person where id = any (${given('ids')})` },
})
