import { z } from 'zod'
import { count, defineTable, given, sql } from './db/table.ts'

export const Marks = z.array(z.object({ file: z.string(), revision: z.number(), marks: z.record(z.string(), z.string()), own: z.array(z.string()).readonly().optional(), named: z.string().optional() }).readonly()).readonly()
export type Marks = z.infer<typeof Marks>
export const Look = z.object({ number: count, after: z.preprocess((value) => value instanceof Int32Array ? Array.from(value) : value, z.array(z.number().int()).readonly()), marks: Marks }).readonly()
export type Look = z.infer<typeof Look>
export const look = defineTable('look', {
  add: { run: sql`insert into look (request_id, number, after, marks) values (${given('request')}, ${given('number')}, ${given('after')}, ${given('marks')}::text::jsonb)` },
  since: { gives: Look, run: sql`select number, after, marks from look where request_id = ${given('request')} and number > ${given('after')} order by number` },
  forget: { run: sql`delete from look where at < now() - interval '30 days'` },
})
