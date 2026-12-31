import { Schema } from 'effect'
import { defineTable, given, sql } from './db/table.ts'

export const job = defineTable('job', {
  care: {
    run: sql`insert into job (id, what, about, due_at) values (${given('id')}, ${given('what')}, ${given('about')}, now() + make_interval(secs => ${given('seconds')})) on conflict do nothing`,
  },
  forget: { run: sql`delete from job where done_at < now() - interval '7 days'` },
  waiting: {
    gives: Schema.Struct({ what: Schema.String }),
    run: sql`select what from job where about = ${given('about')} and done_at is null`,
  },
})
