import { Schema } from 'effect'
import { date } from '@office/core'
import { defineTogether, given, sql } from '../db/table.ts'

export const door = defineTogether([], {
  behindAddress: {
    gives: Schema.Struct({
      organisation_id: Schema.String,
      organisation: Schema.String,
      person_id: Schema.String,
      person: Schema.String,
      app: Schema.String,
      app_name: Schema.String,
      kind: Schema.Literals(['web', 'agent']),
      only_reads: Schema.Boolean,
      principals: Schema.Array(Schema.String),
      administrator: Schema.Boolean,
      heard_at: date,
      is_recent: Schema.Boolean,
    }),
    run: sql`select * from door.behind_address(${given('key')})`,
  },
  keepOnce: {
    run: sql`select door.keep_once(${given('print')}, ${given('kind')}, ${given('sealed')}, ${given('seconds')})`,
  },
  takeOnce: {
    gives: Schema.Struct({ sealed: Schema.String }),
    run: sql`select sealed from door.take_once(${given('print')}, ${given('kind')})`,
  },
})
