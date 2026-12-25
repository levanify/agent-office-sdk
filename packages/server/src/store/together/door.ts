import { z } from 'zod'
import { defineTogether, given, sql } from '../db/table.ts'

export const door = defineTogether([], {
  behindAddress: {
    gives: z.object({
      organisation_id: z.string(),
      organisation: z.string(),
      person_id: z.string(),
      person: z.string(),
      app: z.string(),
      app_name: z.string(),
      kind: z.enum(['web', 'agent']),
      only_reads: z.boolean(),
      principals: z.array(z.string()),
      administrator: z.boolean(),
      heard_at: z.date(),
      is_recent: z.boolean(),
    }),
    run: sql`select * from door.behind_address(${given('key')})`,
  },
  keepOnce: {
    run: sql`select door.keep_once(${given('print')}, ${given('kind')}, ${given('sealed')}, ${given('seconds')})`,
  },
  takeOnce: {
    gives: z.object({ sealed: z.string() }),
    run: sql`select sealed from door.take_once(${given('print')}, ${given('kind')})`,
  },
})
