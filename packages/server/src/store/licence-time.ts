import { Schema } from 'effect'
import { date } from '@office/core'
import { defineTable, given, sql } from './db/table.ts'

export const LicenceTime = Schema.Struct({
  issued: date,
  latest: date,
  ahead_last: Schema.NullOr(date),
  ahead_seconds: Schema.NullOr(Schema.Finite),
})
export type LicenceTime = typeof LicenceTime.Type
export const licenceTime = defineTable('licence_time', {
  hold: {
    gives: LicenceTime,
    run: sql`select issued, latest, ahead_last, ahead_seconds from door.licence_time(${given('issued')})`,
  },
  keep: {
    run: sql`select door.keep_licence_time(${given('issued')}, ${given('latest')}, ${given('aheadLast')}, ${given('aheadSeconds')})`,
  },
})
