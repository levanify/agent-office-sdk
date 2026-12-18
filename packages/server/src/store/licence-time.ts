import { z } from 'zod'
import { defineTable, given, sql } from './db/table.ts'

export const LicenceTime = z.object({ issued: z.date(), latest: z.date(), ahead_last: z.date().nullable(), ahead_seconds: z.number().nullable() }).readonly()
export type LicenceTime = z.infer<typeof LicenceTime>
export const licenceTime = defineTable('licence_time', {
  hold: { gives: LicenceTime, run: sql`select issued, latest, ahead_last, ahead_seconds from door.licence_time(${given('issued')})` },
  keep: { run: sql`select door.keep_licence_time(${given('issued')}, ${given('latest')}, ${given('aheadLast')}, ${given('aheadSeconds')})` },
})
