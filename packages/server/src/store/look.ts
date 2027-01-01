import { Schema } from 'effect'
import { turnedInto } from '@office/core'
import { count, defineTable, given, sql } from './db/table.ts'

export const Marks = Schema.Array(
  Schema.Struct({
    file: Schema.String,
    revision: Schema.Finite,
    marks: Schema.Record(Schema.String, Schema.String),
    own: Schema.optional(Schema.Array(Schema.String)),
    named: Schema.optional(Schema.String),
  }),
)
export type Marks = typeof Marks.Type
export const Look = Schema.Struct({
  number: count,
  after: Schema.Union([
    Schema.Array(Schema.Int),
    turnedInto(Schema.instanceOf(Int32Array), (all): readonly number[] => Array.from(all)),
  ]),
  marks: Marks,
})
export type Look = typeof Look.Type
export const look = defineTable('look', {
  add: {
    run: sql`insert into look (request_id, number, after, marks) values (${given('request')}, ${given('number')}, ${given('after')}, ${given('marks')}::text::jsonb)`,
  },
  since: {
    gives: Look,
    run: sql`select number, after, marks from look where request_id = ${given('request')} and number > ${given('after')} order by number`,
  },
  forget: { run: sql`delete from look where at < now() - interval '30 days'` },
})
