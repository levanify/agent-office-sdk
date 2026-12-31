import { Schema } from 'effect'
import { defineTogether, given, sql } from '../db/table.ts'

export const crowd = defineTogether(['principal', 'grant', 'member', 'person'], {
  asksAbout: {
    gives: Schema.Struct({ principal: Schema.String }),
    run: sql`select principal from door.asks_about(${given('organisation')})`,
  },
  hear: {
    run: sql`select door.hear(${given('organisation')}, its.principal, its.kind, its.called, its.people, its.whole) from jsonb_to_recordset(${given('heard')}::text::jsonb) its(principal text, kind text, called text, people jsonb, whole boolean)`,
  },
  sharedFrom: {
    gives: Schema.Struct({ id: Schema.String, name: Schema.String }),
    run: sql`select id, name from door.shared_from(${given('principals')}::text[])`,
  },
  holdsFile: {
    gives: Schema.Struct({ id: Schema.String }),
    run: sql`select id from door.holds_file(${given('file')}, ${given('principals')}::text[])`,
  },
})
